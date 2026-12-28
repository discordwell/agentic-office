// Every address names the draft the batch applies to, whatever the items before it do, so the draft a batch makes
// does not depend on the order its items were sent in. All or none: any refusal returns before a byte is kept.
import { formulaCells, spillingCells } from "../../core/calc/index.ts";
import { folded, type Folded } from "../../core/sheet-ops/fold.ts";
import type {
  RefusalReason,
  SheetChartFact,
  SheetEffect,
  SheetNoteFact,
  SheetReceiptNote,
} from "@agentic-office/contracts";
import type {
  CellAt,
  ChartOp,
  FormatCells,
  JoinRows,
  OpId,
  PartName,
  SetNotes,
  SheetOp,
} from "@agentic-office/types";
import { askedAt } from "../../core/calc/index.ts";
import { signerOf } from "../../core/comments/look.ts";
import { rewrittenCells } from "../../core/refs/apply.ts";
import { oneFormula } from "../../core/refs/one-formula.ts";
import { tableReaders } from "../../core/refs/parts/headings.ts";
import { pivotsAsked } from "../../core/refs/parts/pivots.ts";
import { blocksOf, phase4, phase5, type LineOpsOutcome } from "../../core/refs/phases.ts";
import { cellBefore, cellThrough, planLines, type LineOp } from "../../core/refs/plan.ts";
import type { HolderChange } from "../../core/refs/types.ts";
import { refreshCaches } from "../../core/sheet-ops/chart-caches.ts";
import { applyCharts, type ChartsDone } from "../../core/sheet-ops/charts.ts";
import { applyNotes, type NotesDone } from "../../core/sheet-ops/notes.ts";
import { circularRefusal } from "../../core/sheet-ops/circular.ts";
import { cutTexts } from "../../core/sheet-ops/cut-text.ts";
import { addressAt, type CellWrite } from "../../core/sheet-ops/context.ts";
import type { SheetDraft, SheetOpsContext } from "../../core/sheet-ops/index.ts";
import { settle } from "../../core/sheet-ops/settle.ts";
import type { EngineWrites } from "../../core/sheet-write/index.ts";
import type { StyleTable, WorkbookModel } from "../../core/sml/index.ts";
import { numberedAs } from "./classes.ts";
import { besideNote } from "./beside-note.ts";
import { factsOfBatch, type BatchFacts, type LinePhase } from "./batch-facts.ts";
import { declaredCells, withHeadings, writesOf } from "./batch-cells.ts";
import { cellPhase, cellsWritten, isCellOp } from "./phase-cells.ts";
import { formedIn, formsPhase } from "./phase-forms.ts";
import { headingPhase, type HeadingPhase } from "./phase-headings.ts";
import { joinPhase, withPrintAreas, type JoinPhase } from "./phase-join.ts";
import { layoutPhase, tablesFirst, totalsNote, type FormatAt } from "./phase-layout.ts";
import { changedCells, takesDefaultOf, tabsPhase, withHeld, type TabPhaseOut } from "./phase-tabs.ts";

export type { BatchFacts } from "./batch-facts.ts";

export type Composed =
  | {
      readonly ok: true;
      readonly next: SheetDraft;
      readonly effect: SheetEffect;
      readonly engine: EngineWrites;
      readonly facts: BatchFacts;
    }
  | {
      readonly ok: false;
      readonly reason: RefusalReason;
      readonly index: number | null;
      readonly also?: readonly RefusalReason[] | undefined;
    };
type Failed = Extract<Composed, { ok: false }>;

const refused = (reason: RefusalReason, index: number | null): Failed => ({ ok: false, reason, index });
const isLine = (op: SheetOp): op is LineOp => op.op === "insert" || op.op === "delete";
const isFormat = (op: SheetOp): op is FormatCells => op.op === "format";
const isChart = (op: SheetOp): op is ChartOp =>
  op.op === "add_chart" || op.op === "edit_chart" || op.op === "delete_chart";
const isJoin = (op: SheetOp): op is JoinRows => op.op === "join_rows";
const isNotes = (op: SheetOp): op is SetNotes => op.op === "set_notes";

interface Numbered<T> {
  readonly op: T;
  readonly id: OpId;
  readonly index: number;
}
function pick<T extends SheetOp>(
  ops: readonly SheetOp[],
  first: OpId,
  is: (o: SheetOp) => o is T,
): Numbered<T>[] {
  const out: Numbered<T>[] = [];
  ops.forEach((op, index) => {
    if (is(op)) out.push({ op, id: (first + index) as OpId, index });
  });
  return out;
}

/** phase4 and phase5 return a refusal as the line operations' outcome type, which is never an applied one there. */
const failedOf = (o: LineOpsOutcome): Failed =>
  o.ok ? refused({ code: "core_fault", guard: "post_write_check", id: "line_phase" }, null) : o;

/** Phases 4 and 5: the core's line operations (core/refs), each numbered by its place in the whole batch. */
function linePhase(
  book: SheetDraft,
  lines: readonly Numbered<LineOp>[],
  ctx: SheetOpsContext,
  notes: SheetReceiptNote[],
): LinePhase | Failed {
  const planned = planLines(
    lines.map((l) => l.op),
    0 as OpId,
  );
  if (!Array.isArray(planned)) return refused(planned, null);
  const renumbered = planned.map((p) => {
    const l = lines[p.change.index];
    return l === undefined ? p : { ...p, change: { ...p.change, op: l.id, index: l.index } };
  });
  const p4 = phase4(book, renumbered, ctx);
  if (!("done" in p4)) return failedOf(p4);
  notes.push(...p4.notes);
  const p5 = phase5(p4.book, blocksOf(p4.book, p4.done), ctx, notes, oneFormula(book, p4.book, p4.done));
  if (!("made" in p5)) return failedOf(p5);
  return { p4, p5 };
}

/** Phase 2's rule, which the line operations do not hold: no cell item writes a line the batch deletes. */
function writesDeleted(
  draft: SheetDraft,
  cells: readonly CellWrite[],
  changes: readonly HolderChange[],
): Failed | null {
  const lost = cells.find((w) => cellThrough(w.at, changes) === null);
  if (lost === undefined) return null;
  const at = addressAt(draft.model, lost.at);
  return refused(
    {
      code: "invalid_input",
      issues: [
        {
          path: "ops",
          problem: `${at} is written and its line deleted in one call`,
          expected: "the write and the delete in two calls",
          didYouMean: null,
        },
      ],
    },
    null,
  );
}

interface Phases {
  readonly cells: readonly CellWrite[];
  readonly charts: readonly SheetChartFact[];
  readonly chartParts: readonly PartName[];
  readonly chartsDeclared: NonNullable<SheetEffect["charts"]>;
  readonly cellNotes: readonly SheetNoteFact[];
  readonly noteParts: readonly PartName[];
  readonly notesDeclared: NonNullable<SheetEffect["notes"]>;
  /** The batch's format ops, which set widths and panes, and those of them whose cells already were so. */
  readonly formats: readonly FormatAt[];
  readonly quiet: readonly number[];
  readonly cellParts: readonly PartName[];
  readonly changes: readonly HolderChange[];
  readonly lines: LinePhase | null;
  readonly headings: HeadingPhase;
  readonly joins: JoinPhase;
  readonly tabs: TabPhaseOut;
  readonly notes: SheetReceiptNote[];
  /** The numbering of the classes the model read: the next draft keeps its ids. */
  readonly classes: StyleTable;
  /** The formulas of several cells that the batch works in, folded before it. */
  readonly fold: Folded | null;
}

/** The batch's chart ops, on the book its tabs left. */
function chartPhase(book: SheetDraft, ops: readonly SheetOp[], first: OpId): ChartsDone | Failed {
  const chartOps = pick(ops, first, isChart);
  if (chartOps.length === 0) return { book, parts: [], facts: [], declared: [] };
  const charts = applyCharts(book, chartOps);
  return "reason" in charts ? refused(charts.reason, charts.index) : charts;
}

/** The batch's notes ops, on the book its charts left. */
function notesPhase(
  book: SheetDraft,
  ops: readonly SheetOp[],
  ctx: SheetOpsContext,
): NotesDone | Failed {
  const notes = pick(ops, ctx.firstOp, isNotes);
  if (notes.length === 0) return { book, parts: [], facts: [], declared: [] };
  // A note is the person's: Excel shows its author atop it, so it names the person, not the agent.
  const done = applyNotes(book, notes, signerOf(ctx.actor));
  return "reason" in done ? refused(done.reason, done.index) : done;
}

/** `classes` numbers the draft the batch makes: the draft's own, or for a replay the latest draft's. */
export async function composeBatch(
  start: SheetDraft,
  ops: readonly SheetOp[],
  ctx: SheetOpsContext,
  classes: StyleTable = start.model.styles,
): Promise<Composed> {
  const notes: SheetReceiptNote[] = [];
  const fold = folded(start, ops);
  if (typeof fold === "string") return refused({ code: "core_fault", guard: "post_write_check", id: `fold: ${fold}` }, null);
  const draft = fold?.book ?? start;
  const cells = cellPhase(draft, pick(ops, ctx.firstOp, isCellOp), ctx, notes);
  if ("reason" in cells) return { ok: false, ...cells };
  const afterCells = cellsWritten(draft, cells);
  if ("code" in afterCells) return refused(afterCells, null);
  let book = afterCells.book;
  const lineOps = pick(ops, ctx.firstOp, isLine);
  let lines: LinePhase | null = null;
  if (lineOps.length > 0) {
    const l = linePhase(book, lineOps, ctx, notes);
    if ("reason" in l) return l;
    lines = l;
    book = l.p5.book;
  }
  const changes = lines?.p4.done.map((d) => d.change) ?? [];
  const lost = writesDeleted(draft, cells.writes, changes);
  if (lost !== null) return lost;
  notes.push(...cells.beside.flatMap((b) => besideNote(book.model, b, changes)));
  const headings = headingPhase(draft, book, cells.writes, changes, ctx.firstOp, notes);
  if ("reason" in headings) return refused(headings.reason, headings.index);
  const joins = joinPhase(headings.book, pick(ops, ctx.firstOp, isJoin), ctx.filterTakesRows === true);
  if ("reason" in joins) return refused(joins.reason, joins.index);
  const tabs = tabsPhase(joins.book, ops, ctx.firstOp);
  if ("reason" in tabs) return refused(tabs.reason, tabs.index);
  const charts = chartPhase(tabs.book, ops, ctx.firstOp);
  if ("reason" in charts) return charts;
  const noted = notesPhase(charts.book, ops, ctx);
  if ("reason" in noted) return noted;
  const cellParts = afterCells.edits.map((e) => e.part);
  const formats = pick(ops, ctx.firstOp, isFormat).map(({ op, index }) => ({ op, index }));
  return settled(
    start,
    noted.book,
    {
      cells: cells.writes,
      formats,
      quiet: cells.idle,
      cellParts,
      changes,
      lines,
      headings,
      joins,
      tabs,
      charts: charts.facts,
      chartParts: charts.parts,
      chartsDeclared: charts.declared,
      cellNotes: noted.facts,
      noteParts: noted.parts,
      notesDeclared: noted.declared,
      notes,
      classes,
      fold,
    },
    ctx,
  );
}

/** The formulas whose answer found something in its way, which a change of any cell may have taken out of it. */
const inTheWay = (model: WorkbookModel): CellAt[] =>
  spillingCells(model).flatMap((c) => (c.formula?.storage === "dynamic_array" && c.cached?.kind === "error" && c.cached.e === "#SPILL!" ? [c.at] : []));

/** The formulas that read the same cells of several sheets, =SUM(Jan:Dec!B2), where a sheet put in may stand among those. */
const acrossNew = (model: WorkbookModel, isNew: boolean): CellAt[] => (isNew ? formulaCells(model).flatMap((c) => (c.formula?.refs.some((r) => r.kind === "three_d") === true ? [c.at] : [])) : []);

/** Phase 7: one recalculation of everything the batch reached, then the effect the guard verifies. */
async function settled(
  draft: SheetDraft,
  book: SheetDraft,
  ph: Phases,
  ctx: SheetOpsContext,
): Promise<Composed> {
  const { changes, lines, headings, joins, tabs } = ph;
  const later = [changes, headings.spelled, joins.grown, tabs.renames, tabs.removed].some((x) => x.length > 0);
  const written = ph.cells.flatMap((w) => {
    const at = cellThrough(w.at, changes);
    return at === null ? [] : [{ w, at }];
  });
  const sent = writesOf(written, lines);
  const formulas = sent.filter((w) => w.content?.kind === "formula").map((w) => w.at);
  const re = lines === null ? { all: [], placed: [], grown: [] } : rewrittenCells(lines.p4.done);
  // Tables first: a formula over a new table's column is worked out with the table there, and so is one the file held
  // before there was such a table; a total in a table's last row reads the rows above it, once that is its totals row.
  const wrote = sent.flatMap((w) => (w.content === undefined ? [] : [w.at]));
  const tabled = tablesFirst(book, ph.formats, changes, { formulas, wrote, grown: re.grown }, ctx.wholeSave === true);
  if ("reason" in tabled) return refused(tabled.reason, tabled.index);
  const cellsNow = withHeadings(written, tabled.headings, ctx.firstOp, (at) => cellBefore(at, changes));
  const writes = writesOf(cellsNow, lines);
  const circular = circularRefusal(tabled.book.model, formulas);
  if (circular !== null) return refused(circular, null);
  ph.notes.push(...tabled.totals.map((t) => totalsNote(tabled.book, t)));
  const anew = new Set([...tabled.declared.map((t) => t.name), ...tabled.totals.map((t) => t.table)]);
  const named = [...headings.seeds, ...[...anew].flatMap((name) => tableReaders(tabled.book.model, name))];
  const trusted = askedAt(ctx.trusted, (at) => cellBefore(at, changes));
  const through = (cells: readonly CellAt[]): CellAt[] => cells.flatMap((at) => cellThrough(at, changes) ?? []);
  const reached = [...re.all, ...joins.seeds, ...tabs.seeds, ...acrossNew(tabled.book.model, tabs.added.length + tabs.removed.length > 0), ...through(ph.fold?.cells ?? []), ...inTheWay(tabled.book.model)];
  const sheetsOf = (m: WorkbookModel): string => JSON.stringify(m.sheets.map((x) => [x.key, x.name]));
  const moved = later || sheetsOf(draft.model) !== sheetsOf(tabled.book.model) ? { placed: [...re.placed, ...tabs.placed], was: (at: CellAt) => cellBefore(at, changes) } : null;
  const s = await settle({ ...ctx, trusted }, draft, tabled.book, writes, { rewritten: reached, named, moved, cleared: through(ph.fold?.cells ?? []) });
  if ("code" in s) return refused(s, null);
  // Each new formula's number format, once the cells it reads hold their values and before widths are fitted to it.
  const formed = ctx.wholeSave === true ? formsPhase(draft, s.next, formulas, ph.formats, changes) : null;
  if (formed !== null && "code" in formed) return refused(formed, null);
  ph.notes.push(...(formed?.notes ?? []));
  const shown = [...writes.map((w) => w.at), ...s.recalculated];
  const laid = layoutPhase({ ...tabled, book: formed?.book ?? s.next }, ph.formats, ph.quiet, changes, shown, {
    ...ctx,
    takes: takesDefaultOf(ctx.printDefault, tabs),
  });
  if ("reason" in laid) return refused(laid.reason, laid.index);
  const cached = refreshCaches(laid.book, [...shown, ...changedCells(tabs)], formedIn(draft, laid.book, changes, formed), ph.chartParts);
  if (typeof cached === "string")
    return refused({ code: "core_fault", guard: "post_write_check", id: cached }, null);
  const pivots = pivotsAsked(draft, cached.book, [...shown, ...changedCells(tabs)]);
  if (typeof pivots === "string")
    return refused({ code: "core_fault", guard: "post_write_check", id: pivots }, null);
  if (pivots.older.length > 0) ph.notes.push({ note: "pivot_older", pivots: pivots.older });
  const next: SheetDraft = { ...pivots.book, model: numberedAs(pivots.book.model, ph.classes) };
  if (s.chainDropped) ph.notes.push({ note: "calc_chain_removed" });
  ph.notes.push(...cutTexts(next.model, shown));
  const parts = new Set<PartName>([
    ...ph.cellParts,
    ...(lines?.p4.done.flatMap((d) => [...d.edits.map((e) => e.part), ...d.parts]) ?? []),
    ...(lines?.p5.edits.map((e) => e.part) ?? []),
    ...headings.parts,
    ...joins.parts,
    ...tabs.parts,
    ...s.edits.map((e) => e.part),
    ...s.removed,
    ...(formed?.parts ?? []),
    ...laid.parts,
    ...ph.chartParts,
    ...ph.noteParts,
    ...cached.parts,
    ...pivots.parts,
  ]);
  const layout = joins.structure.length === 0 ? laid.effect : withPrintAreas(laid.effect, draft, joins.book);
  const joined = [...headings.spelled, ...joins.grown];
  const own: SheetEffect = {
    format: "xlsx",
    cells: declaredCells(next, cellsNow, { lines, joined }, re.grown, later, formed?.xfs),
    coordinates: {
      draft: ctx.draft,
      shifts: changes.map((c) => ({
        sheet: c.sheet,
        axis: c.axis,
        at: c.at,
        delta: c.delta,
        op: c.op,
      })),
      renames: tabs.renames,
      added: tabs.added,
      removed: tabs.removed,
      by: ctx.actor,
    },
    recalculated: s.recalculated,
    parts: [...parts],
    ...(layout.length === 0 ? {} : { layout }),
    ...(laid.tables.length === 0 ? {} : { tables: laid.tables }),
    ...(ph.chartsDeclared.length === 0 ? {} : { charts: ph.chartsDeclared }),
    ...(ph.notesDeclared.length === 0 ? {} : { notes: ph.notesDeclared }),
  };
  const grown = [...re.grown, ...joins.grown.map((g) => g.at)];
  const facts = factsOfBatch(draft, next, ph, cellsNow, s.facts, grown, laid.facts);
  return { ok: true, next, effect: withHeld(own, tabs), engine: s.engine, facts };
}
