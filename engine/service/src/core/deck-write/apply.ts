// The text, bullet and span-format phases of a deck batch: words, then levels, then moves, then span formats, each
// op planned against the draft the batch names. Every guard runs before anything is written, so a refusal writes
// nothing. The plan is then written into the package, the model read back, the anchors inherited, and the effect
// declared for verifyDeckEffect. FormatCore runs core/deck-ops' look and slide phases around these and owns the
// save, the reopen and the receipt text.
import type { DeckEffect, DeckNote, FitFact, RefusalReason } from "@agentic-office/contracts";
import type {
  AddDrawing,
  AddPicture,
  AddShapes,
  AnchorId,
  AnchorMap,
  BulletsOp,
  DeckChartOp,
  DeckAnchorEntry,
  DeckFormatRuns,
  DeleteUnits,
  InsertParagraphs,
  OpId,
  PartName,
  ReplaceWords,
  SlideKey,
  TableOp,
} from "@agentic-office/types";
import { AnchorMapMismatch } from "../anchors/bind.ts";
import { packagePart } from "../opc/index.ts";
import { bindDeckAnchors } from "../anchors/deck-bind.ts";
import type { DeckState } from "../pieces/state.ts";
import { readDeck } from "../pml/index.ts";
import { inheritedMap, settleGroups } from "./anchors.ts";
import { compile } from "./compile.ts";
import { declareUnits } from "./declared.ts";
import { planAddChart } from "./chart-add.ts";
import { planChartData } from "./chart-data.ts";
import { planChartLook } from "./chart-look-op.ts";
import { writeCharts } from "./chart-words.ts";
import { altsFollowed } from "./own-alt.ts";
import { planDelete } from "./delete.ts";
import { withDirections } from "./directions.ts";
import { fitFacts } from "./fit.ts";
import { atFullSize } from "./full-size.ts";
import { planFormat } from "./format.ts";
import { planInsert } from "./insert.ts";
import { planCellLines } from "./cell-lines.ts";
import { planLevels } from "./levels.ts";
import { planMove } from "./move.ts";
import { planReplace } from "./replace.ts";
import { joined, stops } from "./expect.ts";
import { planAddDrawing } from "./drawing/add.ts";
import { planAddPicture } from "./picture-add.ts";
import { planAddShapes } from "./shapes/add.ts";
import { planAddTable } from "./table/add.ts";
import { finishTables, planEditTable } from "./table/edit.ts";
import { unitText } from "./lines.ts";
import { unitAt } from "./units.ts";
import { DeckWork, type DeckWriteContext, type Facts, type NewMember } from "./work.ts";

export type DeckTextOp =
  | ReplaceWords
  | InsertParagraphs
  | DeleteUnits
  | DeckFormatRuns
  | BulletsOp
  | TableOp
  | AddShapes
  | AddDrawing
  | AddPicture
  | DeckChartOp;

export type DeckWriteOutcome =
  | {
      readonly ok: true;
      readonly next: DeckState;
      readonly effect: DeckEffect;
      readonly words: Facts["words"];
      readonly made: Facts["made"];
      readonly formats: Facts["formats"];
      readonly pieces: Facts["pieces"];
      /** "2 entrance effects of {g3y5pq}", "the build of {b5p8ef}". */
      readonly removedWith: readonly string[];
      /** What the receipt says beside them: a new bullet that shows from the start while its box builds. */
      readonly said: readonly string[];
      readonly notes: readonly DeckNote[];
      readonly fit: readonly FitFact[];
      /** Parts the batch added, for the names a replay must take again. */
      readonly newParts: readonly PartName[];
    }
  | { readonly ok: false; readonly reason: RefusalReason; readonly index: number | null };

/** A deck call holds up to 400 ops: a deck-wide rename is often more than 100 edits. */
const MAX_OPS = 400;

/** Words, then levels, then moves, then span formats, then tables and shapes; within a phase, the batch's order. */
const PHASE: Readonly<Record<DeckTextOp["op"], number>> = {
  replace_words: 0,
  insert_paragraphs: 0,
  delete_units: 0,
  set_level: 1,
  move_bullets: 2,
  deck_format_runs: 3,
  add_table: 4,
  edit_table: 4,
  add_shapes: 4,
  add_picture: 4,
  add_drawing: 4,
  chart_data: 0,
  add_chart: 0,
  chart_look: 0,
};

function plan(w: DeckWork, op: DeckTextOp, index: number, id: OpId): RefusalReason | null {
  switch (op.op) {
    case "replace_words":
      return planReplace(w, op, index, id);
    case "insert_paragraphs":
      return op.where === "all" ? planCellLines(w, op, index, id) : planInsert(w, op, index, id);
    case "delete_units":
      return planDelete(w, op, index, id);
    case "set_level":
      return planLevels(w, op, index, id);
    case "move_bullets":
      return planMove(w, op, index, id);
    case "deck_format_runs":
      return planFormat(w, op, index, id);
    case "add_table":
      return planAddTable(w, op, index, id);
    case "edit_table":
      return planEditTable(w, op, index, id);
    case "add_shapes":
      return planAddShapes(w, op, index, id);
    case "add_drawing":
      return planAddDrawing(w, op, index, id);
    case "add_picture":
      return planAddPicture(w, op, index, id);
    case "chart_data":
      return planChartData(w, op, index, id);
    case "add_chart":
      return planAddChart(w, op, index, id);
    case "chart_look":
      return planChartLook(w, op, index, id);
  }
}

const refused = (reason: RefusalReason, index: number | null): DeckWriteOutcome => ({
  ok: false,
  reason,
  index,
});
const fault = (id: string, index: number | null = null): DeckWriteOutcome =>
  refused({ code: "core_fault", guard: "post_write_check", id }, index);

/** The anchors of a new group's members, and theirs. */
const membersOf = (ms: readonly NewMember[]): AnchorId[] =>
  ms.flatMap((m) => [m.anchor, ...membersOf(m.members ?? [])]);

/** The slides the batch touches, and the pieces on each whose fit it reports. */
function changedPieces(w: DeckWork): Map<SlideKey, Set<AnchorId>> {
  const out = new Map<SlideKey, Set<AnchorId>>();
  const put = (slide: SlideKey, a: AnchorId | null): void => {
    if (a === null) return;
    out.set(slide, (out.get(slide) ?? new Set()).add(a));
  };
  for (const b of w.bodies.values()) {
    if (!b.changed() || b.loc.piece === null) continue;
    const top = b.loc.path;
    put(
      b.loc.slide.key,
      w.bound.anchorOf(b.loc.slide.key, top.length > 1 ? "member" : "piece", top),
    );
  }
  for (const p of w.pieces) {
    put(p.slide.key, p.anchor);
    for (const a of membersOf(p.members ?? [])) put(p.slide.key, a);
  }
  return out;
}

/** The piece, cell or notes that holds each changed body: its text changed, so its line may. */
function holders(w: DeckWork, have: ReadonlySet<AnchorId>): Facts["declared"] {
  const out: Facts["declared"][number][] = [];
  for (const b of w.bodies.values()) {
    if (!b.changed() || have.has(b.loc.holder) || out.some((d) => d.anchor === b.loc.holder))
      continue;
    const kind =
      b.loc.path[0] === -1
        ? "notes"
        : b.loc.cell !== null
          ? "cell"
          : b.loc.path.length > 1
            ? "member"
            : "piece";
    out.push({
      op: b.slots.find((s) => s.by !== null)?.by ?? w.opId(0),
      anchor: b.loc.holder,
      kind,
      text: null,
      box: null,
    });
  }
  return out;
}

function touchedSlides(w: DeckWork): Set<SlideKey> {
  return new Set([
    ...[...w.bodies.values()].map((b) => b.loc.slide.key),
    ...w.deleted.keys(),
    ...w.pieces.map((p) => p.slide.key),
    ...w.tables.map((t) => t.slide.key),
    ...w.notes.keys(),
  ]);
}

function anchorsAfter(w: DeckWork, next: DeckState["deck"]): AnchorMap<DeckAnchorEntry> | string {
  try {
    const map = settleGroups(w, next, inheritedMap(w), touchedSlides(w));
    bindDeckAnchors(next, map);
    return map;
  } catch (e) {
    if (e instanceof AnchorMapMismatch) return `anchors: ${e.message}`;
    throw e;
  }
}

/** Anchors the batch gave units that had none: a paragraph its piece stood for until the piece held more, a group. */
function minted(w: DeckWork, draft: DeckState, next: DeckState): Facts["made"] {
  const had = new Set([
    ...draft.anchors.entries.map((e) => e.anchor),
    ...w.facts.made.map((m) => m.anchor),
  ]);
  const bound = bindDeckAnchors(next.deck, next.anchors);
  return next.anchors.entries.flatMap((e) => {
    if (had.has(e.anchor)) return [];
    const u = unitAt(bound, e.anchor);
    const label = u.ok ? (unitText(u.value) ?? "") : "";
    const slide = next.deck.slides.findIndex((s) => s.key === e.slide) + 1;
    return [{ op: w.opId(0), anchor: e.anchor, kind: e.kind, slide, label, from: null }];
  });
}

export function applyDeckWrites(
  draft: DeckState,
  ops: readonly DeckTextOp[],
  ctx: DeckWriteContext,
): DeckWriteOutcome {
  if (ops.length === 0) return refused({ code: "no_change", index: 0, why: "empty_batch" }, null);
  if (ops.length > MAX_OPS)
    return refused(
      { code: "limit_exceeded", limit: "ops_per_call", max: MAX_OPS, got: ops.length },
      null,
    );
  const w = new DeckWork(draft, ctx);
  const order = ops
    .map((op, index) => ({ op, index }))
    .sort((a, b) => PHASE[a.op.op] - PHASE[b.op.op] || a.index - b.index);
  let refusal: RefusalReason | null = null;
  let at = 0;
  for (const { op, index } of order) {
    const r = joined(refusal, plan(w, op, index, w.opId(index)));
    if (r !== null && refusal === null) at = index;
    refusal = r;
    if (stops(r)) break;
  }
  if (refusal !== null) return refused(refusal, at);
  const tables = finishTables(w);
  if (tables !== null) return refused(tables, null);
  const books = writeCharts(w);
  if (books !== null) return refused(books, null);
  const c = compile(w);
  if (!c.ok) return refused(c.reason, null);
  const read = readDeck(c.built.doc);
  if (!read.ok)
    return fault(`the model of the written deck: ${read.refusal.reason} ${read.refusal.detail}`);
  const anchors = anchorsAfter(w, read.model);
  if (typeof anchors === "string") return fault(anchors);
  const bodies = [...w.bodies.values()].flatMap((b) =>
    b.changed() && b.loc.cell === null && b.loc.path.length === 1 && b.loc.path[0] !== -1
      ? [{ slide: b.loc.slide.key, path: b.loc.path }]
      : [],
  );
  const sized = atFullSize({ doc: c.built.doc, deck: read.model, anchors }, ctx.onlyAsked === true ? [] : bodies, ctx.fonts);
  if (typeof sized === "string") return fault(sized);
  const turned = withDirections(draft, sized.state, c.built.parts);
  if (typeof turned === "string") return fault(turned);
  const followed = altsFollowed(draft, turned.state, c.built.parts);
  if (typeof followed === "string") return fault(followed);
  const next = followed.state;
  const fit = fitFacts(draft, next, changedPieces(w), ctx.fonts);
  const live = new Set(anchors.entries.map((e) => e.anchor));
  const removed = anchors.retired
    .slice(draft.anchors.retired.length)
    .map((r) => ({ op: r.byOp ?? w.opId(0), anchor: r.anchor }));
  const made = [...w.facts.made.filter((m) => live.has(m.anchor)), ...minted(w, draft, next)];
  const declared = declareUnits(
    next,
    [...w.facts.declared, ...holders(w, new Set(w.facts.declared.map((d) => d.anchor)))],
    live,
  );
  if (!declared.ok) return fault(declared.why);
  const effect: DeckEffect = {
    format: "pptx",
    declared: declared.units,
    made: made.map((m) => ({ op: m.op, anchor: m.anchor, kind: m.kind, from: m.from })),
    removed,
    slideOrder: read.model.slides.flatMap((s) =>
      anchors.entries.filter((e) => e.slide === s.key && e.kind === "slide").map((e) => e.anchor),
    ),
    fit,
    parts: followed.parts,
  };
  const newParts = c.built.parts.filter(
    (p) => packagePart(draft.doc, p) === undefined && packagePart(next.doc, p) !== undefined,
  );
  return {
    ok: true,
    next,
    effect,
    words: w.facts.words,
    made,
    formats: w.facts.formats,
    pieces: w.facts.pieces,
    removedWith: [
      ...c.removedWith,
      ...c.built.unreached.map((p) => `${p}, which nothing else used`),
    ],
    said: [
      ...w.facts.said,
      ...c.said,
      ...(sized.drawn === 0
        ? []
        : [
            `${sized.drawn === 1 ? "a box" : `${sized.drawn} boxes`} stored shrunk now drawn at full size: the words fit`,
          ]),
    ],
    notes: w.facts.notes,
    fit,
    newParts,
  };
}
