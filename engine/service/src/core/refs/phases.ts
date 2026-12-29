// Phases 4 and 5 of a batch: every change on the draft the one before it left, in plan.ts's order, through the
// guards and every holder; then the new lines' styles, fills and whole-line looks, and the payload planned by
// core/sheet-ops' set_cells on the draft that holds them.
import type { RefusalReason, SheetReceiptNote, StructureFact } from "@agentic-office/contracts";
import type { CellAt, InsertLines, OpId, PartName, XfIndex } from "@agentic-office/types";
import type { PartEdit } from "../opc/index.ts";
import type { SheetOpsContext, SheetDraft, SheetOpsOutcome } from "../sheet-ops/index.ts";
import type { CellWrite, LineWrite, PlanContext } from "../sheet-ops/context.ts";
import { StringTable, StyleWriter, writeCells, type CellChange } from "../sheet-write/index.ts";
import { lineLooksEdits, type RowHeightGiven } from "../sheet-write/line-looks.ts";
import { regionsOf } from "../regions/index.ts";
import type { Region, SheetModel, WorkbookModel } from "../sml/index.ts";
import { aroundOf, type Between } from "./between.ts";
import { columnFormula } from "./column-formula.ts";
import type { EdgeMoved } from "./row-frames.ts";
import { newLineCells, planPayload, type Block, type NewCell } from "./fill.ts";
import { shiftStored, siteOf, type FormulaShift } from "./formulas.ts";
import { deleteExpectProblem, insertProblem, lineSheet, splitProblem } from "./guards.ts";
import { rewriteAll, type Rewritten } from "./holders.ts";
import { looksLine } from "./looks-line.ts";
import { columnBlocks, partsProblem } from "./new-column.ts";
import type { Again } from "./one-formula.ts";
import { cellThrough, lineThrough, type Planned } from "./plan.ts";
import { readersOf } from "./readers.ts";
import type { Change } from "./span.ts";
import { applyChange, written } from "./step.ts";
import { structureFact } from "./structure.ts";
import type { HolderBook, HolderChange } from "./types.ts";
import { joined, landingOf, notWidenedNotes, type Landing } from "./widen.ts";

export type LineOpsOutcome =
  | (Extract<SheetOpsOutcome, { ok: true }> & { readonly structure: readonly StructureFact[] })
  | Extract<SheetOpsOutcome, { ok: false }>;

export const refused = (reason: RefusalReason, index: number | null): LineOpsOutcome => ({
  ok: false,
  reason,
  index,
});

export interface Done {
  readonly change: HolderChange;
  readonly insert: InsertLines | null;
  /** The formulas whose value the change may move, where the draft before it held them (readers.ts). */
  readonly readers: readonly CellAt[];
  readonly rw: Rewritten;
  readonly edits: readonly PartEdit[];
  /** As Stepped's. */
  readonly parts: readonly PartName[];
  readonly landing: Landing | null;
  /** The block whose rows the new lines' formulas, header and looks go by: the one they join or, a column, stand beside. */
  readonly block: Region | null;
  readonly fact: StructureFact;
  /** A rows insert's: by column, the formula its new rows take from the cells around them as it made them. */
  readonly around: ReadonlyMap<number, string>;
  /** A rows insert's: the batch deleted the rows right below them just before, so those took no part in `around`. */
  readonly belowGone: boolean;
}

export interface Phase4 {
  readonly book: HolderBook;
  readonly done: Done[];
  readonly notes: SheetReceiptNote[];
}

/**
 * The guards of one change that read the draft, then the change itself. `gone` is the sheet before the batch deleted
 * the rows right below a rows insert, the change just before it; `start` is the book as the batch found it.
 */
function one(
  book: HolderBook,
  p: Planned,
  ctx: SheetOpsContext,
  notes: SheetReceiptNote[],
  gone: SheetModel | null,
  start: WorkbookModel,
  before: readonly Done[],
): { book: HolderBook; done: Done } | RefusalReason {
  const sheet = lineSheet(book.model, p.change);
  if ("code" in sheet) return sheet;
  // Rows the batch has put in are empty yet, so the region a new column joins is read where the batch began.
  const [on, model] = p.insert?.axis === "cols" ? [lineSheet(start, p.change), start] : [sheet, book.model];
  const landing =
    p.insert === null || "code" in on ? null : withEnd(landingOf(model, on, p.insert, ctx.classes), p.change, before);
  const plain = p.insert === null || "code" in on || !ctx.classes;
  const block = plain || p.insert.axis === "rows" ? (landing?.region ?? null) : (columnBlocks(model, on, p.insert)[0] ?? null);
  const grow = landing?.grow ?? null;
  const c: HolderChange = { ...p.change, grow: grow !== null && ctx.filterTakesRows === true ? { ...grow, filter: true } : grow };
  // A whole save's deletes name the lines of the version it began from, and its own writes may have changed their labels.
  const problem =
    p.insert !== null
      ? (insertProblem(sheet, c, ctx.wholeSave === true) ?? (plain ? null : partsProblem(p.insert, block, c.index)))
      : ctx.wholeSave === true
        ? null
        : deleteExpectProblem(book.model, sheet, c, p.expect ?? []);
  if (problem !== null) return problem;
  const split = splitProblem(sheet, c);
  if (split !== null) return split;
  const readers = readersOf(book, c);
  const s = applyChange(book, c);
  if ("refused" in s) return s.refused;
  if (landing !== null && landing.notWidened !== null) {
    const probe = rewriteAll(book, { ...c, grow: landing.notWidened });
    if (!("refused" in probe))
      notes.push(...notWidenedNotes(s.book.model, probe.widened, ctx.draft));
  }
  const region = landing === null ? null : block;
  const facts = region === null ? [] : [`in region ${region.id}`];
  const after = s.book.model.sheets.find((x) => x.key === c.sheet);
  const rows = p.insert !== null && c.axis === "row" && after !== undefined;
  return {
    book: s.book,
    done: {
      change: c,
      insert: p.insert,
      readers,
      rw: s.rewritten,
      edits: s.edits,
      parts: s.parts,
      landing,
      block,
      fact: structureFact(sheet, c, s.rewritten, region, facts),
      around: rows ? aroundOf(after, c.at, c.delta, gone) : new Map(),
      belowGone: rows && gone !== null,
    },
  };
}

/**
 * Rows put in at a list's top, where the batch put rows in at its end before: these are empty yet, so the list read now
 * ends above them, and the spans of its rows end at them.
 */
function withEnd(landing: Landing | null, c: Change, before: readonly Done[]): Landing | null {
  const { grow } = landing ?? {};
  if (landing === null || grow == null || c.at !== grow.first) return landing;
  const changes = before.map((d) => d.change);
  let last = grow.last;
  for (const [k, { change }] of before.entries())
    if (change.sheet === c.sheet && change.grow !== null && change.delta > 0 && lineThrough(change.at, c.sheet, "row", changes.slice(k + 1)) === last + 1) last += change.delta;
  return { ...landing, grow: { ...grow, last } };
}

export function phase4(
  draft: SheetDraft,
  planned: readonly Planned[],
  ctx: SheetOpsContext,
): Phase4 | LineOpsOutcome {
  let book: HolderBook = draft;
  const done: Done[] = [];
  const notes: SheetReceiptNote[] = [];
  let was: HolderBook = draft;
  for (const p of planned) {
    const r = one(book, p, ctx, notes, goneBelow(was, done.at(-1), p), draft.model, done);
    if ("code" in r) return refused(r, p.change.index);
    [was, book] = [book, r.book];
    done.push(r.done);
  }
  return { book, done, notes };
}

/**
 * Of a rows insert, the sheet in `was`, the book before the change just made, when that change deleted the rows
 * right below it: plan.ts puts a delete before an insert at the same line. Null when no such delete came just before.
 */
function goneBelow(was: HolderBook, last: Done | undefined, p: Planned): SheetModel | null {
  const [c, d] = [p.change, last?.change];
  if (p.insert === null || c.axis !== "row" || d === undefined) return null;
  if (d.sheet !== c.sheet || d.axis !== "row" || d.delta >= 0 || d.at !== c.at) return null;
  return was.model.sheets.find((x) => x.key === c.sheet) ?? null;
}

/**
 * A new column's data rows as the batch leaves them: those of its region, `r` at the batch's start, that it keeps, and
 * the rows it inserts among them. A row it puts in is empty until phase 5, where a region read then would end.
 */
function dataRowsOf(book: HolderBook, r: Region, done: readonly Done[]): number[] {
  const changes = done.map((d) => d.change);
  if (r.source === "excel_table") {
    const s = book.model.sheets.find((x) => x.key === r.sheet);
    const data = s && regionsOf(s, book.model).find((x) => x.source === r.source && x.id === r.id)?.data;
    return data === undefined ? [] : lines(data.first, data.last);
  }
  const kept = lines(r.data.first, r.data.last).map((row) => lineThrough(row, r.sheet, "row", changes));
  const news = done.flatMap((d, k) =>
    d.insert?.axis === "rows" && d.change.sheet === r.sheet && joined(r, d.insert)
      ? lines(d.change.at, d.change.at + d.change.delta - 1).map((row) =>
          lineThrough(row, r.sheet, "row", changes.slice(k + 1)),
        )
      : [],
  );
  return [...kept, ...news].filter((row) => row !== null).toSorted((a, b) => a - b);
}

const lines = (first: number, last: number): number[] =>
  Array.from({ length: Math.max(0, last - first + 1) }, (_, k) => first + k);

/**
 * The formulas an insert's new rows took from the cells around them as it made them, each moved through the later
 * changes as the first new row's formula moves, by its column as they leave it; one they would break is left out.
 */
function aroundThrough(book: HolderBook, d: Done, later: readonly Change[]): Map<number, string> {
  const out = new Map<number, string>();
  const site = siteOf(book.model, d.change.sheet);
  for (const [was, held] of d.around) {
    const col = lineThrough(was, d.change.sheet, "col", later);
    let text: string | null = held;
    for (const c of later) {
      if (text === null) break;
      const r: FormulaShift = shiftStored(text, site, c);
      text = r.ok && r.broken.length === 0 ? r.text : null;
    }
    if (col !== null && text !== null) out.set(col, text);
  }
  return out;
}

/** Each insert's new lines in the coordinates the batch leaves, with what fills them. */
export function blocksOf(book: HolderBook, done: readonly Done[]): Block[] {
  const changes: Change[] = done.map((d) => d.change);
  return done.flatMap((d, k): Block[] => {
    const ins = d.change;
    const insert = d.insert;
    if (insert === null) return [];
    const later = changes.slice(k + 1);
    const line = (n: number): number | null => lineThrough(n, ins.sheet, ins.axis, later);
    const first = line(ins.at);
    const last = line(ins.at + ins.delta - 1);
    if (first === null || last === null) return [];
    const cross = ins.axis === "row" ? "col" : "row";
    // A new column's region is read at the batch's start, a row insert's where it was made.
    const from = ins.axis === "row" ? changes.slice(k) : changes;
    const before = ins.at > 1 ? line(ins.at - 1) : null;
    const block: Omit<Block, "looks"> = {
      op: ins.op,
      index: ins.index,
      insert,
      first,
      last,
      before,
      region: d.block,
      beside: d.landing?.beside ?? [],
      rows: d.landing?.rows ?? [],
      place: (n) => lineThrough(n, ins.sheet, cross, from),
      cell: (at) => cellThrough(at, from),
      formula: columnFormula(book.model, d, first, changes),
      dataRows: insert.axis === "cols" && d.block !== null ? dataRowsOf(book, d.block, done) : [],
      // The batch deletes the row above or the row below: the cells around them are those the insert put them
      // between.
      around: ins.at > 1 && (before === null || d.belowGone) ? aroundThrough(book, d, later) : null,
    };
    const sheet = book.model.sheets.find((s) => s.key === ins.sheet);
    return [{ ...block, looks: looksLine(sheet, book.model.styles, block) }];
  });
}

interface Phase5 {
  readonly book: HolderBook;
  readonly edits: PartEdit[];
  readonly made: NewCell[];
  /** Each column of a rows insert between two formulas, filled or left empty (between.ts). */
  readonly between: Between[];
  /** Cells the file had, right under new rows, that keep a formula which reads past these (one-formula.ts). */
  readonly past: readonly Again[];
  /** Each rows insert whose new rows take their looks from the data below them, by its op: that row. */
  readonly looksBelow: ReadonlyMap<OpId, number>;
  /** Each line at a list's edge that went to the new row there. */
  readonly edges: readonly EdgeMoved[];
  readonly payload: CellWrite[];
}

/**
 * The whole-line look each new line takes from the line its cells take theirs from, as Excel's insert copies a row's
 * or a column's format. A column inside a <col> span took the span's look already, as the span grew over it.
 */
function lineLooks(
  model: WorkbookModel,
  blocks: readonly Block[],
  styles: StyleWriter,
): LineWrite[] {
  return blocks.flatMap((b): LineWrite[] => {
    const sheet = model.sheets.find((s) => s.key === b.insert.sheet);
    const axis = b.insert.axis;
    const lines = axis === "rows" ? sheet?.rows : sheet?.cols;
    const held = b.looks === null ? null : (lines?.get(b.looks)?.xf ?? null);
    // A column insert's number format is the new columns' own look too, so a value typed in them later shows in it.
    const fmt = axis === "cols" ? b.insert.numberFormat : undefined;
    const xf =
      fmt === undefined ? held : styles.withProps(held ?? (0 as XfIndex), { numberFormat: fmt });
    if (xf === null || lines === undefined) return [];
    const out: LineWrite[] = [];
    for (let n = b.first; n <= b.last; n++)
      if (lines.get(n)?.xf !== xf)
        out.push({ op: b.op, line: { sheet: b.insert.sheet, axis, n }, xf });
    return out;
  });
}

/** The height set by hand of the row whose look each new row takes, as a row Excel puts in has it. */
function rowHeightsOf(model: WorkbookModel, blocks: readonly Block[]): RowHeightGiven[] {
  return blocks.flatMap((b): RowHeightGiven[] => {
    const sheet = model.sheets.find((s) => s.key === b.insert.sheet);
    const like = b.insert.axis === "rows" && b.looks !== null && sheet?.heightsByHand.has(b.looks) === true ? sheet.rows.get(b.looks) : undefined;
    if (sheet === undefined || like?.size == null || like.hidden) return [];
    const height = like.size;
    return Array.from({ length: b.last - b.first + 1 }, (_, k) => ({ sheet: sheet.key, row: b.first + k, height }));
  });
}

/**
 * Phase 5's writes: the new lines' styles and fills, their whole-line looks, then the payload planned on the draft
 * that holds them, so a value typed in a new line's empty cell takes the line's look. `again`: the
 * formulas that go on from the row above (one-formula.ts).
 */
export function phase5(
  book: HolderBook,
  blocks: readonly Block[],
  ctx: SheetOpsContext,
  notes: SheetReceiptNote[],
  again: readonly Again[],
): Phase5 | LineOpsOutcome {
  const styles = new StyleWriter(book.doc, book.model);
  const { cells: made, between, edges } = newLineCells(book, blocks, styles, ctx.classes, again);
  const lines = lineLooks(book.model, blocks, styles);
  const first = writeAll(
    book,
    made.map((m) => m.change),
    styles,
    "new_lines",
  );
  if ("code" in first.book) return refused(first.book, null);
  const { doc, model } = first.book;
  const looks = lineLooksEdits(doc, model, lines, rowHeightsOf(book.model, blocks));
  const lined = written(first.book, looks, "new_line_looks");
  if ("code" in lined) return refused(lined, null);
  const pc: PlanContext = {
    ...(ctx.writesSpills === true ? { writesSpills: true } : {}),
    doc: lined.doc,
    model: lined.model,
    base: ctx.base,
    classes: ctx.classes,
    expectOptional: true,
    styles: new StyleWriter(lined.doc, lined.model),
    notes,
  };
  const payload = planPayload(pc, lined, blocks, ctx.draft);
  if (!Array.isArray(payload)) return refused(payload.refused, payload.index);
  const changes = payload.map((w) => ({
    at: w.at,
    xf: w.xf,
    ...(w.content === undefined ? {} : { content: w.content }),
  }));
  const second = writeAll(lined, changes, pc.styles, "payload");
  if ("code" in second.book) return refused(second.book, null);
  const edits = [...first.edits, ...looks, ...second.edits];
  const looksBelow = new Map(
    blocks.flatMap((b) => (b.looks === null || b.looks === b.before ? [] : [[b.op, b.looks] as const])),
  );
  return { book: second.book, edits, made, between, past: again.filter((a) => !a.fresh), looksBelow, edges, payload };
}

function writeAll(
  book: HolderBook,
  changes: readonly CellChange[],
  styles: StyleWriter,
  what: string,
): { book: HolderBook | RefusalReason; edits: PartEdit[] } {
  if (changes.length === 0 && styles.edit() === null) return { book, edits: [] };
  const strings = new StringTable(book.doc, book.model);
  const edits: PartEdit[] = writeCells(book.doc, book.model, changes, strings);
  for (const e of [strings.edit(), styles.edit()]) if (e !== null) edits.push(e);
  return { book: written(book, edits, what), edits };
}
