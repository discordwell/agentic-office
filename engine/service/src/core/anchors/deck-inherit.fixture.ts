// anchors_inherit: drawn decks and drawn batches. A batch moves paragraphs within and across slides, restacks pieces,
// makes paragraphs, adds slides, removes paragraphs, pieces and slides, and moves and removes bullet groups.
// inheritDeckAnchors must give what a model gives that carries each anchor on its unit in nested lists and reads
// paths by position: every untouched anchor kept, each removed one retired with its op, and none issued twice. The
// batch is drawn against the units alone; the model then plays it with the group rules.
import type {
  AnchorId,
  AnchorMap,
  DeckAnchorEntry,
  DraftRev,
  OpId,
  SlideKey,
} from "@agentic-office/types";
import * as fc from "fast-check";
import { inheritDeckAnchors, type DeckAnchorEdits, type DeckPlace } from "./deck-inherit.ts";
import {
  all,
  clone,
  entriesOf,
  find,
  holdersOf,
  modelInherit,
  namer,
  nth,
  paragraphsOf,
  put,
  unit,
  type Slide,
  type Unit,
} from "./deck-model.fixture.ts";

const OPS = [
  "move",
  "restack",
  "make",
  "add_slide",
  "remove",
  "remove_piece",
  "remove_slide",
  "retag",
  "drop_group",
] as const;
type OpKind = (typeof OPS)[number];
interface Step {
  readonly kind: OpKind;
  readonly a: number;
  readonly b: number;
  readonly c: number;
}
interface PieceShape {
  readonly paragraphs: number;
  readonly table: boolean;
  readonly members: number;
  readonly group: boolean;
  /** The paragraph a drawn group rides on, modulo the body's paragraphs: after a lead-in line, mid-body, or last. */
  readonly host: number;
}
export interface DeckInheritCase {
  readonly slides: readonly { readonly pieces: readonly PieceShape[]; readonly notes: number }[];
  readonly steps: readonly Step[];
}
const step: fc.Arbitrary<Step> = fc.record({
  kind: fc.constantFrom(...OPS),
  a: fc.nat(),
  b: fc.nat(),
  c: fc.nat({ max: 3 }),
});
const pieceShape: fc.Arbitrary<PieceShape> = fc.record({
  paragraphs: fc.nat({ max: 5 }),
  table: fc.boolean(),
  members: fc.nat({ max: 2 }),
  group: fc.boolean(),
  host: fc.nat(),
});
const caseArb: fc.Arbitrary<DeckInheritCase> = fc.record({
  slides: fc.array(
    fc.record({
      pieces: fc.array(pieceShape, { minLength: 1, maxLength: 4 }),
      notes: fc.nat({ max: 3 }),
    }),
    { minLength: 1, maxLength: 4 },
  ),
  steps: fc.array(step, { maxLength: 8 }),
});

export function deckInheritCases(
  runs: number,
  seed: number,
): (readonly [number, DeckInheritCase])[] {
  return fc.sample(caseArb, { numRuns: runs, seed }).map((c, i) => [i, c] as const);
}

function build(c: DeckInheritCase, name: () => AnchorId): Slide[] {
  const paragraphs = (n: number): Unit[] =>
    n < 2 ? [] : Array.from({ length: n }, () => unit(name(), "paragraph"));
  return c.slides.map((s, k) => ({
    key: (256 + k) as SlideKey,
    anchor: name(),
    pieces: s.pieces.map((p): Unit => {
      const anchor = name();
      if (p.table) {
        const row = (): Unit =>
          unit(
            "" as AnchorId,
            "piece",
            [0, 1].map(() => unit(name(), "cell", paragraphs(p.paragraphs % 3))),
          );
        return unit(anchor, "piece", [row(), row()]);
      }
      if (p.members > 0)
        return unit(
          anchor,
          "piece",
          Array.from({ length: p.members }, () => unit(name(), "member", paragraphs(p.paragraphs))),
        );
      const units = paragraphs(p.paragraphs);
      const host = nth(units, p.host);
      if (p.group && host !== undefined) host.groups.push(name());
      return unit(anchor, "piece", units);
    }),
    notes: unit(name(), "notes", paragraphs(s.notes === 1 ? 2 : s.notes)),
  }));
}

function placeOf(c: number, target: Unit, holder: boolean): DeckPlace {
  if (holder) return c % 2 === 0 ? { firstIn: target.anchor } : { lastIn: target.anchor };
  return c % 2 === 0 ? { after: target.anchor } : { before: target.anchor };
}

const ORDER: Readonly<Record<OpKind, number>> = {
  move: 0,
  restack: 0,
  make: 1,
  add_slide: 2,
  remove: 3,
  remove_piece: 3,
  remove_slide: 3,
  drop_group: 3,
  retag: 4,
};

interface Edits {
  readonly moved: DeckAnchorEdits["moved"][number][];
  readonly made: DeckAnchorEdits["made"][number][];
  readonly slides: DeckAnchorEdits["slides"][number][];
  readonly removed: DeckAnchorEdits["removed"][number][];
}
interface Draw {
  readonly sim: Slide[];
  readonly edits: Edits;
  readonly made: () => AnchorId;
  /** The map's bullet groups not yet moved or removed. */
  readonly groups: AnchorId[];
}
type Drawer = (d: Draw, s: Step, op: OpId) => void;

/** A paragraph moved before or after another, or first or last into a unit that holds paragraphs. */
const move: Drawer = (d, s, op) => {
  const p = nth(paragraphsOf(d.sim), s.a);
  if (p === undefined) return;
  const holder = s.c >= 2;
  const others = paragraphsOf(d.sim).filter((x) => x !== p);
  const target = holder ? nth(holdersOf(d.sim), s.b) : nth(others, s.b);
  if (target === undefined) return;
  const to = placeOf(s.c, target, holder);
  const w = find(d.sim, p.anchor);
  w?.list.splice(w.index, 1);
  put(d.sim, p, to);
  d.edits.moved.push({ op, anchor: p.anchor, to });
};

const restack: Drawer = (d, s, op) => {
  const slide = nth(d.sim, s.a);
  const p = nth(slide?.pieces ?? [], s.b);
  if (slide === undefined || p === undefined) return;
  const other = nth(
    slide.pieces.filter((x) => x !== p),
    s.c,
  );
  const to: DeckPlace =
    other === undefined || s.c === 0 ? { firstIn: slide.anchor } : { after: other.anchor };
  slide.pieces.splice(slide.pieces.indexOf(p), 1);
  put(d.sim, p, to);
  d.edits.moved.push({ op, anchor: p.anchor, to });
};

const make: Drawer = (d, s, op) => {
  const holder = s.c >= 2;
  const target = holder ? nth(holdersOf(d.sim), s.b) : nth(paragraphsOf(d.sim), s.b);
  if (target === undefined) return;
  const to = placeOf(s.c, target, holder);
  const anchor = d.made();
  put(d.sim, unit(anchor, "paragraph"), to);
  d.edits.made.push({ op, anchor, kind: "paragraph", to });
};

const addSlide: Drawer = (d, _s, op) => {
  const fresh: Slide = {
    key: (1000 + d.edits.slides.length) as SlideKey,
    anchor: d.made(),
    pieces: [unit(d.made(), "piece", [unit(d.made(), "paragraph"), unit(d.made(), "paragraph")])],
    notes: unit(d.made(), "notes"),
  };
  d.sim.push(fresh);
  d.edits.slides.push({ op, entries: entriesOf([fresh]) });
};

const removeFrom =
  (pool: (sim: readonly Slide[]) => Unit[]): Drawer =>
  (d, s, op) => {
    const u = nth(pool(d.sim), s.a);
    const w = u === undefined ? null : find(d.sim, u.anchor);
    if (u === undefined || w === null) return;
    w.list.splice(w.index, 1);
    d.edits.removed.push({ op, anchor: u.anchor });
  };
const pieces = (sim: readonly Slide[]): Unit[] =>
  all(sim)
    .filter((x) => x.u.anchor !== "" && (x.u.kind === "piece" || x.u.kind === "member"))
    .map((x) => x.u);

const removeSlide: Drawer = (d, s, op) => {
  const slide = nth(d.sim, s.a);
  if (slide === undefined || d.sim.length < 2) return;
  d.sim.splice(d.sim.indexOf(slide), 1);
  d.edits.removed.push({ op, anchor: slide.anchor });
};

const dropGroup: Drawer = (d, s, op) => {
  const g = nth(d.groups, s.a);
  if (g === undefined) return;
  d.groups.splice(d.groups.indexOf(g), 1);
  d.edits.removed.push({ op, anchor: g });
};

const retagGroup: Drawer = (d, s, op) => {
  const g = nth(d.groups, s.a);
  const to = nth(paragraphsOf(d.sim), s.b);
  if (g === undefined || to === undefined) return;
  d.groups.splice(d.groups.indexOf(g), 1);
  d.edits.moved.push({ op, anchor: g, to: { group: to.anchor } });
};

const DRAWERS: Readonly<Record<OpKind, Drawer>> = {
  move,
  restack,
  make,
  add_slide: addSlide,
  remove: removeFrom(paragraphsOf),
  remove_piece: removeFrom(pieces),
  remove_slide: removeSlide,
  drop_group: dropGroup,
  retag: retagGroup,
};

/** The batch, drawn against a copy of the units that plays each structural edit as it is drawn, in phase order. */
function drawEdits(c: DeckInheritCase): {
  readonly parent: AnchorMap<DeckAnchorEntry>;
  readonly edits: DeckAnchorEdits;
  readonly slides: readonly Slide[];
} {
  const slides = build(c, namer("u"));
  const parent = { entries: entriesOf(slides), retired: [] };
  const d: Draw = {
    sim: clone(slides),
    edits: { moved: [], made: [], slides: [], removed: [] },
    made: namer("m"),
    groups: parent.entries.filter((e) => e.kind === "bullet_group").map((e) => e.anchor),
  };
  const steps = c.steps
    .map((s, i) => ({ s, op: (i + 1) as OpId }))
    .sort((x, y) => ORDER[x.s.kind] - ORDER[y.s.kind]);
  for (const { s, op } of steps) DRAWERS[s.kind](d, s, op);
  return { parent, edits: d.edits, slides };
}

/** What differs between inheritDeckAnchors and the model on one drawn case; empty is a pass. */
export function deckInheritProblems(c: DeckInheritCase): string[] {
  const { parent, edits, slides } = drawEdits(c);
  const want = modelInherit(slides, edits);
  const got = inheritDeckAnchors(parent, edits, 1 as DraftRev);
  const entries = got.entries
    .map((e) => `${e.anchor}|${e.slide}|${e.kind}|${e.path.join(".")}`)
    .sort();
  const retired = got.retired.map((r) => `${r.anchor}|${r.byOp ?? "null"}`).sort();
  const out: string[] = [];
  const live = new Set(got.entries.map((e) => e.anchor));
  if (live.size !== got.entries.length) out.push("an anchor is live twice");
  for (const r of got.retired)
    if (live.has(r.anchor)) out.push(`{${r.anchor}} is both live and retired`);
  if (entries.join("\n") !== want.entries.join("\n"))
    out.push(`entries differ:\n got ${entries.join(" ")}\nwant ${want.entries.join(" ")}`);
  if (retired.join(" ") !== want.retired.join(" "))
    out.push(`retired differ: got ${retired.join(" ")}, want ${want.retired.join(" ")}`);
  return out;
}
