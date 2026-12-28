// Phase 5 of a batch: what the new lines hold. Each new cell takes the xf of the cell before it, the row above or
// the column to the left, as a plain insert does in every arm, or of the data below a header (looks-line.ts). Inside a region, a new row's formula columns fill
// from the cells right above and below when they hold one form, else from the run of rows they end or start, else from
// their groups, translated to the row, as a fill down writes them; a new column takes its header, its formula filled
// down the data rows, and its number format. Anywhere else a new row's cell between two cells of one formula takes it
// (between.ts).
// The values an insert carries go through core/sheet-ops' set planning, so they meet its guards and its classes; a
// value for a formula column is refused unless it is sent as a departure.
import type { CellInput, RefusalReason } from "@agentic-office/contracts";
import {
  columnLetters,
  type CellAt,
  type DraftRev,
  type InsertLines,
  type OpId,
  type SetCells,
  type ValueInput,
  type XfIndex,
} from "@agentic-office/types";
import { shownFormula, tokenizeFormula, translateFormula } from "../formula/index.ts";
import { isFilled } from "../regions/index.ts";
import type { Region, SheetModel } from "../sml/index.ts";
import type { CellChange } from "../sheet-write/index.ts";
import { StyleWriter } from "../sheet-write/index.ts";
import { addressAt, type CellWrite, type PlanContext } from "../sheet-ops/context.ts";
import { planSet } from "../sheet-ops/set.ts";
import { giveAgain, type Again } from "./one-formula.ts";
import { between, newAt, oneFormAround, runBeside, type Between, type Source } from "./between.ts";
import { invalid } from "./guards.ts";
import { inTable } from "./new-column.ts";
import { framed, type EdgeMoved } from "./row-frames.ts";
import type { HolderBook } from "./types.ts";
import type { Beside } from "./widen.ts";

/** An insert's new lines, in the coordinates the whole batch leaves. */
export interface Block {
  readonly op: OpId;
  readonly index: number;
  readonly insert: InsertLines;
  readonly first: number;
  readonly last: number;
  /** The line before them: the row above or the column to the left; null at line 1. */
  readonly before: number | null;
  /** The line whose looks they take: the one before them, or the data below a header or a label (looks-line.ts). */
  readonly looks: number | null;
  readonly region: Region | null;
  /** The lists beside it that the new rows go past, their columns as the batch found them (widen.ts). */
  readonly beside: readonly Beside[];
  /** The same of each new row, where the rows are of several lists and it is of some alone. */
  readonly rows: readonly (readonly Beside[])[];
  /** The base column or row as the batch leaves it, for a line the region names. */
  readonly place: (line: number) => number | null;
  /** A base cell as the batch leaves it. */
  readonly cell: (at: CellAt) => CellAt | null;
  /** A new column's formula as the batch leaves it, and the row it stands for there. */
  readonly formula: { readonly text: string; readonly row: number } | null;
  /** A new column's data rows: its region's as the batch leaves them, the rows the batch puts among them too. */
  readonly dataRows: readonly number[];
  /**
   * Where the batch deletes the row above or the row below: by column, the formula of the cells around then (between.ts
   * aroundOf).
   */
  readonly around: ReadonlyMap<number, string> | null;
}

export interface NewCell {
  readonly op: OpId;
  readonly at: CellAt;
  readonly xf: XfIndex;
  readonly input: CellInput;
  readonly change: CellChange;
  readonly how: "styled" | "filled";
}

const EMPTY: CellInput = { kind: "empty" };

function sheetOf(book: HolderBook, b: Block): SheetModel {
  const s = book.model.sheets.find((x) => x.key === b.insert.sheet);
  if (s === undefined) throw new RangeError(`sheet ${String(b.insert.sheet)} left the workbook`);
  return s;
}

/** A cell of the line a block's new lines take their looks from: its place along that line, its xf, and whether it is empty. */
interface Before {
  readonly n: number;
  readonly xf: XfIndex;
  readonly empty: boolean;
}

/**
 * The cells of the line a block's new lines take their looks from: the sheet's, and the new cells the batch's other inserts placed
 * there, so the cell where a new row crosses a new column takes the look of the cells beside it, as Excel's inserts
 * made one after the other give it.
 */
function lineBefore(sheet: SheetModel, b: Block, out: ReadonlyMap<string, NewCell>): Before[] {
  const line = b.looks;
  if (line === null) return [];
  const rows = b.insert.axis === "rows";
  const own = rows
    ? sheet.cells.row(line)
    : sheet.cells.rowNumbers().flatMap((r) => sheet.cells.get(r, line) ?? []);
  const along = (at: CellAt): number => (rows ? at.col : at.row);
  const placed = [...out.values()].filter(
    (c) => c.at.sheet === sheet.key && (rows ? c.at.row : c.at.col) === line,
  );
  const held = own.map((c) => ({
    n: along(c.at),
    xf: c.xf,
    empty: c.input.kind === "empty" && c.role === "own",
  }));
  const made = placed.map((c) => ({ n: along(c.at), xf: c.xf, empty: c.input.kind === "empty" }));
  return [...held, ...made];
}

/** Whether a column, as the batch leaves it, is one of these lists beside. */
export function columnsBeside(b: Block, lists: readonly Beside[] = b.beside): (col: number) => boolean {
  const spans = lists.map((l) => [b.place(l.left), b.place(l.right)] as const);
  return (col) => spans.some(([left, right]) => left !== null && right !== null && left <= col && col <= right);
}

/** Style-only cells: each new line takes the xf of the line before it, cell by cell. */
function styled(book: HolderBook, b: Block, styles: StyleWriter, out: Map<string, NewCell>): void {
  const sheet = sheetOf(book, b);
  const rows = b.insert.axis === "rows";
  const fmt = rows ? undefined : b.insert.numberFormat;
  const put = (row: number, col: number, from: XfIndex): void => {
    const xf = fmt === undefined ? from : styles.withProps(from, { numberFormat: fmt });
    if (xf === 0) return;
    const at = { sheet: sheet.key, row, col };
    out.set(newAt(at), { op: b.op, at, xf, input: EMPTY, change: { at, xf }, how: "styled" });
  };
  const past = columnsBeside(b, b.beside.filter((l) => l.under));
  const before = lineBefore(sheet, b, out).filter((c) => !rows || !past(c.n));
  if (rows) {
    for (const c of before) {
      const xf = c.empty ? columnLook(b, c.n, c.xf, styles) : c.xf;
      for (let r = b.first; r <= b.last; r++) put(r, c.n, xf);
    }
    return;
  }
  const xfs = new Map(before.map((c) => [c.n, c.xf]));
  for (const r of new Set([...sheet.cells.rowNumbers(), ...b.dataRows, ...xfs.keys()])) {
    const xf = xfs.get(r) ?? (0 as XfIndex);
    if (xf === 0 && !(fmt !== undefined && b.dataRows.includes(r))) continue;
    for (let col = b.first; col <= b.last; col++) put(r, col, xf);
  }
}

/**
 * A new row's look under a cell that holds no value. That cell shows only its fill and border, so the number format,
 * font and alignment a value typed below it shows come from the column's most used look among its values.
 */
function columnLook(b: Block, col: number, above: XfIndex, styles: StyleWriter): XfIndex {
  const p = b.region?.columns.find((x) => b.place(x.col) === col);
  if (p === undefined || p.filled === 0 || p.dominantXf === above) return above;
  return styles.withFrameOf(p.dominantXf, above);
}

type Profile = Region["columns"][number];
type Filled = Required<Pick<Source, "stored" | "array">>;

/**
 * The group's first formula of its own form. The group's first row can be a cell of another form or a value that its
 * run reaches over at the data's edge, so the cell there is not read.
 */
function groupFirst(sheet: SheetModel, b: Block, g: NonNullable<Profile["group"]>): Source | null {
  let found: Source | null = null;
  for (let row = g.first.row; row <= g.last.row; row++) {
    if (g.breaks.some((x) => x.row === row)) continue;
    const at = b.cell({ ...g.first, row });
    const f = at === null ? null : sheet.cells.get(at.row, at.col)?.formula;
    if (at === null || f == null) continue;
    // One formula whose answer lies down the column is no column of formulas, and takes the new rows in by what it reads.
    if (f.storage === "dynamic_array" && !isRepeated(sheet, b, at)) return null;
    const own = { stored: f.stored, array: f.spill !== null, at };
    // The one right under the new rows may read past them, and says another form than the column's.
    if (f.relative === g.relative) return own;
    found ??= own;
  }
  return found;
}

/** Whether another cell of the list's column holds a formula too. */
function isRepeated(sheet: SheetModel, b: Block, at: CellAt): boolean {
  const span = dataSpan(b);
  for (let row = span?.[0] ?? 1; span !== null && row <= span[1]; row++) if (row !== at.row && sheet.cells.get(row, at.col)?.formula != null) return true;
  return false;
}

/** The first and the last data row of the list the new rows join, them included, where the batch leaves it. */
function dataSpan(b: Block): readonly [number, number] | null {
  const r = b.region;
  if (r === null) return null;
  const at = (row: number): number | null => b.cell({ sheet: r.sheet, row, col: r.range.left })?.row ?? null;
  let [top, bottom] = [r.data.first, r.data.last];
  while (top < bottom && at(top) === null) top++;
  while (bottom > top && at(bottom) === null) bottom--;
  return [Math.min(at(top) ?? b.first, b.first), Math.max(at(bottom) ?? b.last, b.last)];
}

/** The rows a formula names that move with it, on its own sheet. */
function movingRows(stored: string): number[] {
  const t = tokenizeFormula(stored);
  return !t.ok ? [] : t.tokens.list.flatMap((k) => (k.kind !== "ref" || k.prefix !== null ? [] : k.target.kind === "cell" ? [k.target.a.row] : k.target.kind === "area" ? [k.target.a.row, k.target.b.row] : [])).flatMap((c) => (c.abs ? [] : [c.n]));
}

/** Whether a formula moved to `row` reads the rows over the data, its headings, where `from` reads the data's own. */
function readsOver(moved: string, from: string, b: Block, row: number): boolean {
  const first = dataSpan(b)?.[0];
  if (first === undefined || row < first) return false;
  const were = movingRows(from);
  return movingRows(moved).some((n, k) => n < first && (were[k] ?? 0) >= first);
}

/**
 * A formula column's formula in a new row's cell, as stored: that of the cells right above and below the new rows when
 * they hold one form, as a fill down writes it, else that of the run of rows they are put at the end or the start of,
 * as a column can hold one formula in one block and another in the next, else the group's first, translated to the cell.
 */
function fillText(book: HolderBook, b: Block, p: Profile, row: number): Filled | undefined {
  const sheet = sheetOf(book, b);
  const col = b.place(p.col);
  if (col === null || p.group === null) return undefined;
  const from = oneFormAround(sheet, b, col) ?? runBeside(sheet, b, col) ?? groupFirst(sheet, b, p.group);
  const down = from === null ? null : translateFormula(from.stored, from.at, { row, col });
  // The first of the rows has the first one's formula, as an opening balance, or none.
  const next = from !== null && down !== null && readsOver(down.text, from.stored, b, row) ? sheet.cells.get(b.last + 1, col) : undefined;
  const opens = next?.formula == null || next.formula.spill !== null ? null : translateFormula(next.formula.stored, next.at, { row, col });
  const moved = next === undefined ? down : opens === null || next?.formula == null || readsOver(opens.text, next.formula.stored, b, row) ? null : opens;
  // One that would read past the sheet's edge there is none for this row.
  return moved === null || moved.offGrid > 0 ? undefined : { stored: moved.text, array: from?.array === true };
}

/**
 * The xf of the cell a block's new rows take their look from in column `col` when it holds a value, xf 0 too;
 * undefined for an empty cell or none.
 */
function heldXf(sheet: SheetModel, b: Block, col: number): XfIndex | undefined {
  const c = b.looks === null ? undefined : sheet.cells.get(b.looks, col);
  return c === undefined || c.input.kind === "empty" ? undefined : c.xf;
}

/** Whether the new rows stand between two data rows that both leave the column empty, as rows older than its formula do. */
function amongEmpty(sheet: SheetModel, b: Block, col: number): boolean {
  const span = dataSpan(b);
  const empty = (row: number): boolean => span !== null && row >= span[0] && row <= span[1] && !isFilled(sheet.cells.get(row, col));
  return b.around?.get(col) === undefined && empty(b.first - 1) && empty(b.last + 1);
}

/** A new row's formula columns, each its group's first formula translated to the row. */
function filled(book: HolderBook, b: Block, out: Map<string, NewCell>): void {
  if (b.insert.axis !== "rows" || b.region === null) return;
  const sheet = sheetOf(book, b);
  // Rows a table did not take, after its last data row where rule 6 did not grow it, are no table rows to fill.
  const table = sheet.tables.find((t) => t.name === b.region?.id);
  if (b.region.source === "excel_table" && (table === undefined || table.range.bottom < b.last))
    return;
  for (const p of b.region.columns) {
    const col = b.place(p.col);
    if (p.role !== "formula" || p.group === null || col === null || amongEmpty(sheet, b, col)) continue;
    for (let row = b.first; row <= b.last; row++) {
      const from = fillText(book, b, p, row);
      if (from === undefined) continue;
      const at = { sheet: sheet.key, row, col };
      const xf = out.get(newAt(at))?.xf ?? heldXf(sheet, b, col) ?? p.dominantXf;
      const content = { kind: "formula", ...from } as const;
      out.set(newAt(at), {
        op: b.op,
        at,
        xf,
        input: { kind: "formula", text: `=${shownFormula(from.stored)}` },
        change: { at, xf, content },
        how: "filled",
      });
    }
  }
}

/** A column inserted inside a table: each new column's header cell holds the name its <tableColumn> took in phase 4
 * (parts/table-columns.ts), so the header row and the column list agree. A table's header cell is read-only to a
 * set, so the payload never writes it. */
function headed(book: HolderBook, b: Block, out: Map<string, NewCell>): void {
  if (b.insert.axis !== "cols") return;
  for (const t of sheetOf(book, b).tables) {
    if (!t.header) continue;
    for (let col = Math.max(b.first, t.range.left); col <= Math.min(b.last, t.range.right); col++) {
      const name = t.columns[col - t.range.left]?.name;
      if (name === undefined) continue;
      const at = { sheet: b.insert.sheet, row: t.range.top, col };
      const xf = out.get(newAt(at))?.xf ?? (0 as XfIndex);
      const content = { kind: "text", s: name } as const;
      out.set(newAt(at), {
        op: b.op,
        at,
        xf,
        input: content,
        change: { at, xf, content },
        how: "filled",
      });
    }
  }
}

/**
 * The cells phase 5's first write places: style-only cells, the formula columns' fills, the formulas new rows take
 * between two of one form (between.ts), and a table's headers; with each column between two formulas, and each line at
 * a list's edge that went to its new last or first row (row-frames.ts). `again`: the
 * formulas that go on from the row above, which a new row's cell takes where it is filled (one-formula.ts).
 */
export function newLineCells(
  book: HolderBook,
  blocks: readonly Block[],
  styles: StyleWriter,
  classes: boolean,
  again: readonly Again[],
): { readonly cells: NewCell[]; readonly between: Between[]; readonly edges: EdgeMoved[] } {
  const out = new Map<string, NewCell>();
  const cols: Between[] = [];
  const edges: EdgeMoved[] = [];
  for (const b of blocks) {
    styled(book, b, styles, out);
    filled(book, b, out);
    for (const x of between(sheetOf(book, b), b, out, classes)) cols.push(x);
    headed(book, b, out);
    const edge = framed(book, b, styles, out);
    if (edge !== null) edges.push(edge);
  }
  giveAgain(again, out);
  for (const b of blocks)
    for (const [k, lists] of b.rows.entries()) {
      const past = columnsBeside(b, lists);
      for (const [key, c] of out) if (c.op === b.op && c.how === "filled" && c.at.row === b.first + k && past(c.at.col)) out.set(key, { ...c, input: EMPTY, change: { at: c.at, xf: c.xf }, how: "styled" });
    }
  return { cells: [...out.values()], between: cols, edges };
}

/** The region's formula column at a base column, which the region fills. */
const formulaProfile = (sheet: SheetModel, b: Block, key: number): Profile | undefined =>
  b.region?.columns.find((p) => p.col === key && p.role === "formula" && p.group !== null && !amongEmpty(sheet, b, b.place(key) ?? key));

/** The base column a value names, in the coordinates the batch leaves, and whether the region fills it. */
function valueColumn(sheet: SheetModel, b: Block, key: number): { col: number | null; formula: boolean } {
  return { col: b.place(key), formula: formulaProfile(sheet, b, key) !== undefined };
}

/** The drafts formula_column's two calls name: the call's base, and the draft the insert would make. */
interface Drafts {
  readonly base: DraftRev;
  readonly next: DraftRev;
}

/**
 * formula_column for an insert's value: the same insert with the values its formula columns fill left out, and the
 * set that types them anyway, with departure, on the draft that insert makes. The new rows exist in no earlier draft,
 * so no call at base can name them.
 */
function formulaColumn(book: HolderBook, b: Block, at: CellAt, d: Drafts): RefusalReason {
  const p = b.region?.columns.find((x) => b.place(x.col) === at.col);
  const sheet = sheetOf(book, b);
  const kept: Record<string, ValueInput>[] = [];
  const typed: Record<string, unknown>[] = [];
  for (const [i, record] of (b.insert.values ?? []).entries()) {
    const left: Record<string, ValueInput> = {};
    for (const [key, value] of Object.entries(record)) {
      const profile = value === null ? undefined : formulaProfile(sheet, b, Number(key));
      const col = b.place(Number(key));
      if (profile === undefined || col === null) {
        left[columnLetters(Number(key))] = value;
        continue;
      }
      const now = fillText(book, b, profile, b.first + i);
      typed.push({
        at: `${columnLetters(col)}${b.first + i}`,
        ...(now === undefined ? {} : { expect: `=${shownFormula(now.stored)}` }),
        value,
        departure: true,
      });
    }
    kept.push(left);
  }
  const rows = {
    before: b.insert.before,
    count: b.insert.count,
    ...(kept.some((r) => Object.keys(r).length > 0) ? { values: kept } : {}),
  };
  return {
    code: "formula_column",
    at: addressAt(book.model, at),
    column: p?.header ?? columnLetters(at.col),
    formula: p?.group?.firstFormula ?? "",
    options: [
      { tool: "sheet.insert", input: { base: d.base, sheet: sheet.name, rows } },
      { tool: "sheet.set", input: { base: d.next, sheet: sheet.name, cells: typed } },
    ],
  };
}

/** The set items an insert's payload makes: values of new rows, and a new column's header and formula. */
function payloadItems(book: HolderBook, b: Block, d: Drafts): SetCells["items"] | RefusalReason {
  const sheet = sheetOf(book, b);
  const items: SetCells["items"][number][] = [];
  const one = (row: number, col: number, value: ValueInput) => {
    const at = { sheet: sheet.key, top: row, left: col, bottom: row, right: col };
    items.push({ at, value });
  };
  const values = b.insert.values ?? [];
  if (values.length > b.insert.count || (values.length > 0 && b.insert.axis !== "rows"))
    return invalid(
      `ops[${b.index}].values`,
      `${values.length} records`,
      "at most one per new row, for rows only",
    );
  for (const [i, record] of values.entries())
    for (const [key, value] of Object.entries(record)) {
      const v = valueColumn(sheet, b, Number(key));
      if (v.col === null)
        return invalid(`ops[${b.index}].values[${i}]`, `column ${key}`, "a column of the sheet");
      const at = { sheet: sheet.key, row: b.first + i, col: v.col };
      if (v.formula && value !== null) return formulaColumn(book, b, at, d);
      one(b.first + i, v.col, value);
    }
  if (b.insert.axis === "cols") columnItems(b, one);
  return items;
}

function columnItems(b: Block, one: (row: number, col: number, value: ValueInput) => void): void {
  const r = b.region;
  if (r === null) return;
  const header =
    r.headerRow === null ? null : b.cell({ sheet: r.sheet, row: r.headerRow, col: r.range.left });
  for (let col = b.first; col <= b.last; col++) {
    if (b.insert.header !== undefined && header !== null && !inTable(r, b.insert))
      one(header.row, col, { text: b.insert.header });
    const f = b.formula;
    if (f === null) continue;
    for (const row of b.dataRows) {
      // A formula that cannot be read goes as written to the planner, which refuses it and says where it stops.
      const text = translateFormula(f.text, { row: f.row, col: b.first }, { row, col })?.text;
      one(row, col, `=${text === undefined ? f.text : shownFormula(text)}`);
    }
  }
}

/** The insert's payload planned by sheet-ops' set_cells on the draft that holds the new lines' styles and fills. */
export function planPayload(
  pc: PlanContext,
  book: HolderBook,
  blocks: readonly Block[],
  next: DraftRev,
): CellWrite[] | { readonly refused: RefusalReason; readonly index: number } {
  const out: CellWrite[] = [];
  for (const b of blocks) {
    const items = payloadItems(book, b, { base: pc.base, next });
    if (!Array.isArray(items)) return { refused: items as RefusalReason, index: b.index };
    if (items.length === 0) continue;
    const p = planSet(pc, { op: "set_cells", items }, b.op);
    if (!p.ok) return { refused: p.reason, index: b.index };
    for (const x of p.writes) out.push(x);
  }
  return out;
}
