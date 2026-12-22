// A deck batch's receipt facts, read off the drafts before and after it as a read shows them: each op's unit with
// its slide, place and class; the words before and after in the line notation with their marks; each changed box's
// summary and facts; the departures the batch added and fixed; every slide renumbered; and what the file proves
// unchanged. The core's own sentences ride along as said and removedWith.
import type {
  DeckApplied,
  DeckDeparture,
  DeckViewSwitches,
  FontMetricsSource,
} from "@agentic-office/contracts";
import { wholeEmu, type AnchorId, type DeckOp, type PartName } from "@agentic-office/types";
import { bindDeckAnchors } from "../../core/anchors/deck-bind.ts";
import { textClasses, type DeckState } from "../../core/pieces/index.ts";
import type { Composed, Numbered } from "./apply.ts";
import { namedBy } from "./resolve.ts";
import { surfacesOf } from "./surfaces.ts";
import type { BatchFacts } from "./types.ts";
import { copiedWith } from "./copied.ts";
import { deletedLines } from "./deleted.ts";
import { chartsNow } from "./charts-now.ts";
import { addLines, duplicateLines, matchLines, moveLines, movedOf } from "./sentences.ts";
import { Shown, type ShownUnit } from "./views.ts";

type Asked = DeckApplied["asked"][number];

/** "left, bullet 3", "title", "table, row 2, column 3", "notes, paragraph 1", "\"Costs by fund\"". */
export function labelOf(u: ShownUnit, anchor: AnchorId): string {
  if (u.slide.anchor === anchor) return `"${titleOf(u)}"`;
  if (u.piece === null) return u.paragraph === null ? "notes" : `notes, paragraph ${u.nth}`;
  const piece = u.piece.placeholder ?? u.piece.label;
  const cell = u.piece.table
    ?.flatMap((row, r) => row.map((c, k) => ({ c, r, k })))
    .find((x) => x.c.anchor === anchor);
  if (cell !== undefined) return `${piece}, row ${cell.r + 1}, column ${cell.k + 1}`;
  if (u.paragraph === null || u.piece.anchor === anchor) return piece;
  return `${piece}, ${u.paragraph.bullet === null ? "paragraph" : "bullet"} ${u.nth}`;
}

function titleOf(u: ShownUnit): string {
  const t = u.slide.pieces.find((p) => p.placeholder === "title");
  const words = t?.units.flatMap((x) => x.paragraphs.map((p) => p.text)).join(" ") ?? "";
  return words === "" ? "untitled" : words;
}

function askedOf(n: Numbered, before: Shown, after: Shown, start: DeckState): Asked {
  const anchors = namedBy(n.op).map((x) => x.anchor);
  const first = anchors[0];
  const u = first === undefined ? null : (after.unit(first) ?? before.unit(first));
  const guard: Asked["guard"] =
    n.op.op === "replace_words" && n.op.anchor === null
      ? "text_only"
      : n.op.op === "replace_words" || n.op.op === "deck_format_runs"
        ? "expect"
        : "label";
  return {
    op: n.id,
    kind: n.op.op,
    anchors,
    slide: u?.slide.number ?? 1,
    label: u === null || first === undefined ? opLabel(n.op) : labelOf(u, first),
    guard,
    klass: first === undefined ? null : classOf(start, first),
  };
}

const opLabel = (op: DeckOp): string =>
  op.op === "add_slide"
    ? `"${op.layout}"`
    : op.op === "set_theme"
      ? "the theme"
      : op.op === "set_file" || op.op === "set_footers"
        ? "the file"
        : op.op === "add_master_picture" || op.op === "edit_master_piece" || op.op === "set_drawn_words" || op.op === "set_drawn_picture"
          ? "the slide masters"
        : op.op === "match"
          ? "the deck"
          : op.op;

/** The class of a paragraph, or of the one paragraph a piece stands for. */
function classOf(state: DeckState, anchor: AnchorId): Asked["klass"] {
  const bound = bindDeckAnchors(state.deck, state.anchors);
  const node = bound.nodeOf(anchor);
  if (node === null) return null;
  const index = state.deck.slides.findIndex((s) => s.key === node.slide);
  const path = node.kind === "paragraph" ? node.path.slice(0, -1) : node.path;
  const p = node.kind === "paragraph" ? (node.path.at(-1) ?? 0) : 0;
  if (node.kind !== "paragraph" && node.kind !== "piece" && node.kind !== "member") return null;
  return classIds(state).get(`${index}|${path.join(".")}|${p}`) ?? null;
}

const CLASS_IDS = new WeakMap<DeckState["deck"], Map<string, Asked["klass"]>>();
function classIds(state: DeckState): Map<string, Asked["klass"]> {
  const hit = CLASS_IDS.get(state.deck);
  if (hit !== undefined) return hit;
  const set = textClasses(state.deck);
  const out = new Map<string, Asked["klass"]>();
  for (const m of set.members) {
    const id = set.of.get(m)?.id;
    if (id !== undefined && m.cell === null && !("notes" in m.at))
      out.set(`${m.slideIndex}|${m.path.join(".")}|${m.paragraph}`, id);
  }
  CLASS_IDS.set(state.deck, out);
  return out;
}

/** Every departure a read of these slides shows. */
function departuresOn(shown: Shown, slides: readonly number[]): Map<string, DeckDeparture> {
  const out = new Map<string, DeckDeparture>();
  for (const n of slides)
    for (const flags of shown.flags(n).values())
      for (const f of flags)
        if (f.flag === "departs") out.set(JSON.stringify(f.departure), f.departure);
  return out;
}

export interface FactsInput {
  readonly start: DeckState;
  readonly composed: Composed;
  readonly ops: readonly Numbered[];
  readonly switches: DeckViewSwitches;
  readonly fonts: FontMetricsSource;
}

function slidesTouched(f: FactsInput): { readonly before: number[]; readonly after: number[] } {
  const { start, composed } = f;
  const next = composed.next;
  const bs = bindDeckAnchors(start.deck, start.anchors);
  const bn = bindDeckAnchors(next.deck, next.anchors);
  const anchors = [
    ...composed.effect.declared.map((d) => d.anchor),
    ...composed.effect.made.map((m) => m.anchor),
    ...composed.effect.removed.map((r) => r.anchor),
    ...f.ops.flatMap((n) => namedBy(n.op).map((x) => x.anchor)),
  ];
  // A unit's slide in either draft: a deleted unit's slide is read after the write too, and a moved one's both slides,
  // so a departure left as it was is never said to be fixed (a delete's receipt).
  const keys = new Set(
    anchors
      .flatMap((a) => [bs.nodeOf(a)?.slide, bn.nodeOf(a)?.slide])
      .filter((k) => k !== undefined),
  );
  const numbers = (deck: DeckState["deck"]): number[] =>
    deck.slides.flatMap((s, i) => (keys.has(s.key) ? [i + 1] : []));
  return { before: numbers(start.deck), after: numbers(next.deck) };
}

export function factsOf(f: FactsInput): BatchFacts {
  const { start, composed } = f;
  const next = composed.next;
  const before = new Shown(start, f.switches, f.fonts);
  const after = new Shown(next, f.switches, f.fonts);
  const runs = composed.runs;
  const touched = slidesTouched(f);
  const was = departuresOn(before, touched.before);
  const now = departuresOn(after, touched.after);
  const looks = runs.flatMap((r) => (r.look === undefined ? [] : [r.look]));
  const dedupe = (xs: readonly DeckDeparture[]): DeckDeparture[] => [
    ...new Map(xs.map((x) => [JSON.stringify(x), x])).values(),
  ];
  const words = runs
    .flatMap((r) => r.words)
    .map((w) => ({
      ...w,
      before: before.words(w.anchor) ?? w.before,
      after: after.words(w.anchor) ?? w.after,
    }));
  const departures = {
    added: dedupe([
      ...[...now].filter(([k]) => !was.has(k)).map(([, d]) => d),
      ...looks.flatMap((l) => l.departures.added),
    ]),
    fixed: dedupe([
      ...[...was].filter(([k]) => !now.has(k)).map(([, d]) => d),
      ...looks.flatMap((l) => l.departures.fixed),
    ]),
    left: dedupe(looks.flatMap((l) => l.departures.left)),
  };
  const slides = runs.flatMap((r) => r.slides?.slides ?? []);
  const order = orderOf(
    start,
    next,
    slides.map((s) => s.anchor),
    after,
  );
  const told = opLines({
    ops: f.ops,
    parts: runs.flatMap((r) => r.newParts),
    before,
    after,
    next,
    words,
    slides,
    order,
    departures,
    fit: composed.effect.fit,
  });
  return {
    asked: f.ops.map((n) => {
      const a = askedOf(n, before, after, start);
      return n.op.op === "move_bullets" ? { ...a, anchors: movedOf(n.op, before) } : a;
    }),
    words,
    pieces: runs.flatMap((r) => r.pieces ?? []),
    slides,
    // A run's made entries carry their op for the effect guard; the receipt's schema holds none.
    made: runs.flatMap((r) =>
      r.made.map((m) => ({
        anchor: m.anchor,
        kind: m.kind,
        slide: m.slide,
        label: m.label,
        from: m.from,
      })),
    ),
    fit: composed.effect.fit,
    departures,
    removedWith: runs.flatMap((r) => r.removedWith),
    reach: looks.find((l) => l.reach !== null)?.reach ?? null,
    surfaces: surfacesOf(start, next),
    boxes: boxesOf(composed, before, after, sourceBoxes(f.ops, before)),
    order,
    said: [
      ...told,
      ...looks.flatMap((l) => l.deckWide.map((x) => `deck-wide: ${x}`)),
      ...runs.flatMap((r) => r.said),
      ...chartsNow(
        composed.effect.declared.map((d) => d.anchor),
        after,
        next,
      ),
    ],
    members: looks.flatMap((l) =>
      l.members.flatMap((m) => {
        const u = after.unit(m.anchor);
        return u === null
          ? []
          : [
              {
                anchor: m.anchor,
                slide: u.slide.number,
                label: labelOf(u, m.anchor),
                look: m.look,
              },
            ];
      }),
    ),
    deckWide: looks.flatMap((l) => l.deckWide),
    classes: looks.flatMap((l) => l.classes),
    formats: runs
      .flatMap((r) => r.formats ?? [])
      .map((x) => ({ anchor: x.anchor, text: x.text, set: x.set })),
    notes: runs.flatMap((r) => r.notes),
  };
}

interface Told {
  readonly ops: readonly Numbered[];
  /** The parts the batch added, from which a copy's own parts are read. */
  readonly parts: readonly PartName[];
  readonly before: Shown;
  readonly after: Shown;
  readonly next: DeckState;
  readonly words: BatchFacts["words"];
  readonly slides: BatchFacts["slides"];
  readonly order: BatchFacts["order"];
  readonly departures: BatchFacts["departures"];
  readonly fit: BatchFacts["fit"];
}

/** What a duplicated slide took with it, from the parts the write added that its slide part reaches. */
function copiedOf(t: Told, copy: AnchorId): string[] {
  const key = bindDeckAnchors(t.next.deck, t.next.anchors).nodeOf(copy)?.slide;
  const part = t.next.deck.slides.find((s) => s.key === key)?.part;
  return part === undefined ? [] : copiedWith(t.next, part, t.parts);
}

/** The sentences of the ops a receipt tells in words: bullet moves, slide copies and matches. */
function opLines(t: Told): string[] {
  const renumbered = t.order.map(
    (o) =>
      `slide ${o.before ?? "?"}${o.title === null ? "" : ` "${o.title}"`} is now ${o.after ?? "gone"}`,
  );
  return t.ops.flatMap((n) => {
    const op = n.op;
    if (op.op === "move_bullets")
      return moveLines(op, movedOf(op, t.before), t.before, t.after, (a) => classOf(t.next, a));
    if (op.op === "duplicate_slide") {
      const copy = t.slides.find((s) => s.op === n.id && s.change === "duplicated")?.anchor;
      const words = t.words.filter((w) => w.op === n.id);
      return copy === undefined
        ? []
        : duplicateLines(op, copy, words, renumbered, t.before, t.after, copiedOf(t, copy));
    }
    if (op.op === "delete_units") return deletedLines(op, t.before, labelOf);
    if (op.op === "add_slide") {
      const added = t.slides.find((s) => s.op === n.id && s.change === "added")?.anchor;
      return added === undefined ? [] : addLines(op, added, renumbered, t.after);
    }
    if (op.op === "match") {
      const scope = op.scope === "deck" ? [] : op.scope;
      const slides = [
        ...new Set(scope.map((a) => t.after.unit(a)?.slide.number ?? 0).filter((x) => x > 0)),
      ];
      return matchLines(t.departures.fixed, slides, t.fit, t.before, t.after);
    }
    return [];
  });
}

/** Each box the batch changed as a read shows it: its summary and its facts. */
/** The boxes a bullet move took bullets from, which a receipt names even when they hold no text now. */
function sourceBoxes(ops: readonly Numbered[], before: Shown): AnchorId[] {
  return ops.flatMap((n) => {
    if (n.op.op !== "move_bullets") return [];
    const first = movedOf(n.op, before)[0];
    const box = first === undefined ? undefined : before.unit(first)?.piece?.anchor;
    return box === undefined ? [] : [box];
  });
}

function boxesOf(
  c: Composed,
  before: Shown,
  after: Shown,
  more: readonly AnchorId[],
): BatchFacts["boxes"] {
  const plural = (n: number, one: string): string => `${n} ${one}${n === 1 ? "" : "s"}`;
  const anchors = [...new Set([...c.effect.fit.map((x) => x.anchor), ...more])];
  return anchors
    .map((anchor) => ({ anchor }))
    .flatMap((x) => {
      const u = after.unit(x.anchor);
      const p = u?.piece;
      if (u === null || p === undefined || p === null || u.piece?.anchor !== x.anchor) return [];
      if (p.flags.some((g) => g.flag === "empty_placeholder"))
        return [
          {
            anchor: x.anchor,
            slide: u.slide.number,
            summary: "",
            facts: ["empty placeholder"],
            wasOver: null,
            paragraphs: [],
          },
        ];
      const units = p.units.filter((v) => v.bullets !== null);
      const bullets = units.reduce((n, v) => n + (v.bullets ?? 0), 0);
      const shown = units.flatMap((v) => v.paragraphs).filter((q) => q.text !== "").length;
      const subs = Math.max(0, shown - bullets);
      const summary =
        units.length === 0
          ? ""
          : `${plural(bullets, "bullet")}${subs === 0 ? "" : `, ${plural(subs, "sub-point")}`}`;
      const was = before.unit(x.anchor)?.piece?.fit ?? null;
      const wasOver =
        was?.status === "overflows" && was.needs !== null ? wholeEmu(was.needs - was.has) : null;
      const paragraphs = p.units
        .flatMap((v) => v.paragraphs)
        .filter((q) => q.text !== "")
        .map((q) => ({ anchor: q.anchor, level: q.level, bullet: q.bullet, text: q.text }));
      return [
        { anchor: x.anchor, slide: u.slide.number, summary, facts: p.facts, wasOver, paragraphs },
      ];
    });
}

/** Every slide whose number changed and that no slide row names, with its title in the draft after. */
export function orderOf(
  start: DeckState,
  next: DeckState,
  rowed: readonly AnchorId[],
  after: Shown,
): BatchFacts["order"] {
  const was = orderInDeck(start);
  const now = orderInDeck(next);
  return now.flatMap((a, i) => {
    const b = was.indexOf(a);
    if (b < 0 || b === i || rowed.includes(a)) return [];
    const u = after.unit(a);
    return [{ anchor: a, title: u === null ? null : titleOf(u), before: b + 1, after: i + 1 }];
  });
}

function orderInDeck(s: DeckState): AnchorId[] {
  const b = bindDeckAnchors(s.deck, s.anchors);
  return s.deck.slides.flatMap((x) => {
    const a = b.anchorOf(x.key, "slide", []);
    return a === null ? [] : [a];
  });
}
