// The model anchors_inherit holds inheritDeckAnchors to (deck-inherit.fixture.ts): units in nested lists, each
// carrying its own anchor, paths read by position, and a batch played on them with the group rules of
// deck-inherit.ts, a second way to the same answer.
import type {
  AnchorId,
  DeckAnchorEntry,
  DeckNodeKind,
  OpId,
  SlideKey,
} from "@agentic-office/types";
import type { DeckAnchorEdits, DeckPlace } from "./deck-inherit.ts";

export interface Unit {
  readonly anchor: AnchorId;
  readonly kind: DeckNodeKind;
  readonly units: Unit[];
  /** The bullet groups that ride on this paragraph. */
  readonly groups: AnchorId[];
}
export interface Slide {
  readonly key: SlideKey;
  readonly anchor: AnchorId;
  readonly pieces: Unit[];
  readonly notes: Unit;
}

export function namer(prefix: string): () => AnchorId {
  let n = 0;
  return () => `${prefix}${(n++).toString(36).padStart(4, "0")}` as AnchorId;
}

export const unit = (anchor: AnchorId, kind: DeckNodeKind, units: Unit[] = []): Unit => ({
  anchor,
  kind,
  units,
  groups: [],
});

/** Every entry of the model, its path read by position. A row is a list with no anchor of its own. */
export function entriesOf(slides: readonly Slide[]): DeckAnchorEntry[] {
  const out: DeckAnchorEntry[] = [];
  const at = (slide: SlideKey, u: Unit, path: readonly number[]): void => {
    if (u.anchor !== "") out.push({ format: "pptx", anchor: u.anchor, kind: u.kind, slide, path });
    for (const g of u.groups)
      out.push({ format: "pptx", anchor: g, kind: "bullet_group", slide, path });
    u.units.forEach((x, i) => at(slide, x, [...path, i]));
  };
  for (const s of slides) {
    out.push({ format: "pptx", anchor: s.anchor, kind: "slide", slide: s.key, path: [] });
    s.pieces.forEach((p, i) => at(s.key, p, [i]));
    at(s.key, s.notes, [-1]);
  }
  return out;
}

export interface Where {
  readonly list: Unit[];
  readonly index: number;
  readonly unit: Unit;
}

export function find(slides: readonly Slide[], anchor: AnchorId): Where | null {
  const look = (list: Unit[]): Where | null => {
    for (const [index, u] of list.entries()) {
      if (u.anchor === anchor) return { list, index, unit: u };
      const inner = look(u.units);
      if (inner !== null) return inner;
    }
    return null;
  };
  for (const s of slides) {
    if (s.anchor === anchor) return null;
    const hit = look(s.pieces) ?? look([s.notes]);
    if (hit !== null) return hit;
  }
  return null;
}

export function all(slides: readonly Slide[]): { u: Unit; parent: DeckNodeKind }[] {
  const out: { u: Unit; parent: DeckNodeKind }[] = [];
  const walk = (list: readonly Unit[], parent: DeckNodeKind): void => {
    for (const u of list) {
      out.push({ u, parent });
      walk(u.units, u.kind);
    }
  };
  for (const s of slides) {
    walk(s.pieces, "slide");
    walk([s.notes], "slide");
  }
  return out;
}

export const nth = <T>(xs: readonly T[], n: number): T | undefined =>
  xs.length === 0 ? undefined : xs[n % xs.length];
export const clone = (slides: readonly Slide[]): Slide[] => structuredClone(slides) as Slide[];
export const paragraphsOf = (s: readonly Slide[]): Unit[] =>
  all(s)
    .filter((x) => x.u.kind === "paragraph")
    .map((x) => x.u);
/** Units a paragraph may go first or last in: text pieces, members, cells and notes. */
export const holdersOf = (s: readonly Slide[]): Unit[] =>
  all(s)
    .filter(
      ({ u }) =>
        u.kind === "notes" ||
        u.kind === "cell" ||
        u.kind === "member" ||
        (u.kind === "piece" &&
          u.anchor !== "" &&
          (u.units.length === 0 || u.units[0]?.kind === "paragraph")),
    )
    .map((x) => x.u);

/** Puts `u` at `to` in the units, as inheritDeckAnchors is asked to. */
export function put(slides: readonly Slide[], u: Unit, to: DeckPlace): void {
  if ("after" in to || "before" in to) {
    const w = find(slides, "after" in to ? to.after : to.before);
    if (w !== null) w.list.splice(w.index + ("after" in to ? 1 : 0), 0, u);
    return;
  }
  const into = "firstIn" in to ? to.firstIn : to.lastIn;
  const s = slides.find((x) => x.anchor === into);
  const list = s?.pieces ?? find(slides, into)?.unit.units;
  if (list === undefined) return;
  if ("firstIn" in to) list.unshift(u);
  else list.push(u);
}

/** A new slide's units from the entries the batch gives it: one piece of paragraphs, and its notes. */
function slideOf(entries: readonly DeckAnchorEntry[]): Slide {
  const own = entries.find((x) => x.kind === "slide");
  const piece = entries.find((x) => x.kind === "piece");
  const notes = entries.find((x) => x.kind === "notes");
  if (own === undefined || piece === undefined || notes === undefined)
    throw new Error("model: a new slide's entries");
  const paras = entries
    .filter((x) => x.kind === "paragraph")
    .map((x) => unit(x.anchor, "paragraph"));
  return {
    key: own.slide,
    anchor: own.anchor,
    pieces: [unit(piece.anchor, "piece", paras)],
    notes: unit(notes.anchor, "notes"),
  };
}

/** The units as a batch plays on them, and what it retires. */
class Model {
  readonly slides: Slide[];
  readonly retired: string[] = [];
  readonly limbo: Set<AnchorId> = new Set();
  readonly explicit: ReadonlySet<AnchorId>;

  constructor(slides: readonly Slide[], edits: DeckAnchorEdits) {
    this.slides = clone(slides);
    this.explicit = new Set([
      ...edits.moved.filter((m) => "group" in m.to).map((m) => m.anchor),
      ...edits.removed.map((r) => r.anchor),
    ]);
  }

  /** Takes a unit out of its list; its groups go to the next paragraph, else the one before, else retire. */
  leave(w: Where, op: OpId): void {
    const next = w.list[w.index + 1] ?? w.list[w.index - 1];
    for (const g of w.unit.groups.splice(0)) {
      if (this.explicit.has(g)) this.limbo.add(g);
      else if (next !== undefined) next.groups.push(g);
      else this.retired.push(`${g}|${op}`);
    }
    w.list.splice(w.index, 1);
  }

  retireAll(u: Unit, op: OpId): void {
    if (u.anchor !== "") this.retired.push(`${u.anchor}|${op}`);
    for (const g of u.groups.splice(0))
      if (this.explicit.has(g)) this.limbo.add(g);
      else this.retired.push(`${g}|${op}`);
    for (const x of u.units) this.retireAll(x, op);
  }

  unhost(anchor: AnchorId): void {
    for (const { u } of all(this.slides)) {
      const i = u.groups.indexOf(anchor);
      if (i >= 0) u.groups.splice(i, 1);
    }
    this.limbo.delete(anchor);
  }

  remove(anchor: AnchorId, op: OpId): void {
    const s = this.slides.find((x) => x.anchor === anchor);
    if (s !== undefined) {
      this.slides.splice(this.slides.indexOf(s), 1);
      this.retired.push(`${s.anchor}|${op}`);
      for (const p of s.pieces) this.retireAll(p, op);
      this.retireAll(s.notes, op);
      return;
    }
    const w = find(this.slides, anchor);
    if (w !== null) {
      this.leave(w, op);
      this.retireAll(w.unit, op);
      return;
    }
    this.unhost(anchor);
    this.retired.push(`${anchor}|${op}`);
  }
}

/** The batch played on the units, phase by phase as deck-inherit.ts plays it. */
export function modelInherit(
  slides: readonly Slide[],
  edits: DeckAnchorEdits,
): { entries: string[]; retired: string[] } {
  const m = new Model(slides, edits);
  for (const x of edits.moved) {
    if ("group" in x.to) continue;
    const w = find(m.slides, x.anchor);
    if (w === null) throw new Error(`model: no ${x.anchor}`);
    m.leave(w, x.op);
    put(m.slides, w.unit, x.to);
  }
  for (const x of edits.made) if (!("group" in x.to)) put(m.slides, unit(x.anchor, x.kind), x.to);
  for (const s of edits.slides) m.slides.push(slideOf(s.entries));
  for (const r of edits.removed) m.remove(r.anchor, r.op);
  const gone = new Set(m.retired.map((x) => x.split("|")[0]));
  for (const x of edits.moved) {
    if (!("group" in x.to) || gone.has(x.anchor)) continue;
    m.unhost(x.anchor);
    find(m.slides, x.to.group)?.unit.groups.push(x.anchor);
  }
  if (m.limbo.size > 0)
    throw new Error(`model: groups left without a paragraph: ${[...m.limbo].join(", ")}`);
  const entries = entriesOf(m.slides).map(
    (e) => `${e.anchor}|${e.slide}|${e.kind}|${e.path.join(".")}`,
  );
  return { entries: entries.sort(), retired: m.retired.sort() };
}
