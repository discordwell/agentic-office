// Where a chart's data sits in its workbook, read from the references of its series: one block of categories down a
// column and one column per series with its name above, as PowerPoint lays it out, or the same block turned on its
// side. A change lays the block out again from its first cell, so its references follow and the cells it left are
// cleared; any other shape of references is not a block, and its data is not rewritten.
import { columnLetters, parseA1, quoteSheet, type Area } from "@agentic-office/types";
import type { CellModel, WorkbookModel } from "../sml/index.ts";
import type { BookCell } from "./book-write.ts";
import type { BlockMove } from "./book-tables.ts";
import { cellPoint } from "./data.ts";
import type { ChartRead } from "./model.ts";

export interface Block {
  readonly sheet: string;
  /** columns: points run down the rows, one column per series; rows: turned on its side. */
  readonly orient: "columns" | "rows";
  /** The row (columns) or column (rows) of the series' names; null when no name is a cell. */
  readonly head: number | null;
  /** The column (columns) or row (rows) of the categories; null when they are no cells. */
  readonly cats: number | null;
  /** Where the points start along the block. */
  readonly start: number;
  /** Each series' column (columns) or row (rows), in the chart's order. */
  readonly lines: readonly number[];
  /** The old count of points. */
  readonly count: number;
}

type Spot = { readonly sheet: string; readonly area: Area };

function spot(ref: string | null): Spot | null {
  if (ref === null) return null;
  const p = parseA1(ref);
  return p.ok && p.sheet !== null ? { sheet: p.sheet, area: p.range } : null;
}

/** A one-line range's orientation, its line and where it starts; null for a block of several lines. */
function lineOf(
  a: Area,
): { orient: "columns" | "rows"; line: number; start: number; end: number } | null {
  if (a.left === a.right) return { orient: "columns", line: a.left, start: a.top, end: a.bottom };
  if (a.top === a.bottom) return { orient: "rows", line: a.top, start: a.left, end: a.right };
  return null;
}

type Line = NonNullable<ReturnType<typeof lineOf>>;
interface Values {
  readonly sheet: string;
  readonly orient: "columns" | "rows";
  readonly lines: readonly Line[];
  readonly first: Line;
}

/** The series' values as lines of one sheet, all starting and ending together and running one way. */
function valuesOf(read: ChartRead): Values | string {
  const vals = read.series.map((s) => spot(s.values.ref));
  const sheet = vals[0]?.sheet ?? "";
  const lines: Line[] = [];
  for (const v of vals) {
    const l = v === null ? null : lineOf(v.area);
    if (v === null || l === null) return "a series' values are not one line of cells";
    lines.push(l);
  }
  const first = lines[0];
  if (first === undefined) return "a series' values are not cells";
  const apart = lines.some(
    (l, i) => vals[i]?.sheet !== sheet || l.start !== first.start || l.end !== first.end,
  );
  if (apart) return "the series' values are not one block";
  if (first.start !== first.end && lines.some((l) => l.orient !== first.orient))
    return "the series run two ways";
  return { sheet, orient: first.orient, lines, first };
}

/** The line of the categories beside the values, null when they are no cells. */
function catsOf(read: ChartRead, v: Values): number | null | string {
  const cat = spot(read.series[0]?.categories.ref ?? null);
  if (cat === null) return null;
  const l = lineOf(cat.area);
  return l === null || cat.sheet !== v.sheet || l.start !== v.first.start
    ? "the categories are not beside the series"
    : l.line;
}

/** The line of the series' names above their values, null when no name is a cell. */
function headOf(read: ChartRead, v: Values): number | null | string {
  const heads = new Set<number>();
  for (const [i, s] of read.series.entries()) {
    const n = s.name?.from === "cell" ? spot(s.name.ref) : null;
    if (n === null) continue;
    const at = v.orient === "columns" ? n.area.left : n.area.top;
    if (n.sheet !== v.sheet || at !== v.lines[i]?.line)
      return "a series' name is not at the head of its values";
    heads.add(v.orient === "columns" ? n.area.top : n.area.left);
  }
  return heads.size > 1 ? "the series' names are not on one line" : ([...heads][0] ?? null);
}

/** The block a chart's references make, or why they make none. */
export function blockOf(read: ChartRead): Block | string {
  const v = valuesOf(read);
  if (typeof v === "string") return v;
  const cats = catsOf(read, v);
  if (typeof cats === "string") return cats;
  const head = headOf(read, v);
  if (typeof head === "string") return head;
  return {
    sheet: v.sheet,
    orient: v.orient,
    head,
    cats,
    start: v.first.start,
    lines: v.lines.map((l) => l.line),
    count: v.first.end - v.first.start + 1,
  };
}

/** The block with the line its table keeps for the series' names, where the chart reads none of them from a cell. */
export function headed(b: Block, book: WorkbookModel): Block {
  const above = b.start - 1;
  const tables = book.sheets.find((x) => x.name.toLowerCase() === b.sheet.toLowerCase())?.tables ?? [];
  const over = (a: Area): boolean => a.top === above && a.bottom === above + b.count && b.lines.every((l) => a.left <= l && l <= a.right);
  return b.head === null && b.orient === "columns" && tables.some((t) => t.header && over(t.range)) ? { ...b, head: above } : b;
}

const cell = (b: Block, line: number, along: number): { row: number; col: number } =>
  b.orient === "columns" ? { row: along, col: line } : { row: line, col: along };

const at = (b: Block, line: number, along: number): string => {
  const c = cell(b, line, along);
  return `${quoteSheet(b.sheet)}!$${columnLetters(c.col)}$${c.row}`;
};

function range(b: Block, line: number, n: number): string {
  const from = at(b, line, b.start);
  const to = cell(b, line, b.start + Math.max(0, n - 1));
  return n <= 1 ? from : `${from}:$${columnLetters(to.col)}$${to.row}`;
}

/** The references after a change to `n` points and `k` series: the categories', and each series' name and values. */
export interface Refs {
  readonly categories: string | null;
  readonly series: readonly { readonly name: string | null; readonly values: string }[];
}

/** How far past the block a free line is looked for. */
const FAR = 200;

/**
 * The columns (or rows) `k` series take: those of the chart's own series, in its order where all stay, else the first
 * of them; and for each more, the next one after them all that holds nothing beside the block's points.
 */
export function linesAfter(b: Block, k: number, book: WorkbookModel | null): number[] {
  if (k <= b.lines.length) return k === b.lines.length ? [...b.lines] : b.lines.toSorted((x, y) => x - y).slice(0, k);
  const cells = cellsOf(b, book);
  const along = [...(b.head === null ? [] : [b.head]), ...Array.from({ length: b.count }, (_, j) => b.start + j)];
  const taken = (line: number): boolean => line === b.cats || along.some((a) => cellPoint(cells(line, a)) !== null || cells(line, a)?.formula != null);
  const lines = [...b.lines];
  for (let line = Math.max(...b.lines) + 1; lines.length < k; line++) if (line > Math.max(...b.lines) + FAR || !taken(line)) lines.push(line);
  return lines;
}

/** The cell of a workbook at a line of the block and a place along it. */
function cellsOf(b: Block, book: WorkbookModel | null): (line: number, along: number) => CellModel | undefined {
  const cells = book?.sheets.find((x) => x.name.toLowerCase() === b.sheet.toLowerCase())?.cells;
  return (line, along) => {
    const c = cell(b, line, along);
    return cells?.get(c.row, c.col);
  };
}

/** The references of the block with `n` points and its series on `lines`. */
export const refsAfter = (b: Block, n: number, lines: readonly number[]): Refs => ({
  categories: b.cats === null ? null : range(b, b.cats, n),
  series: lines.map((line) => ({ name: b.head === null ? null : at(b, line, b.head), values: range(b, line, n) })),
});

/**
 * The cells that give way to a block of `n` points on `lines`, or what stands in its way: a text alone in its row, as a
 * remark under the figures, goes under the last point; anything else is not the chart's to move.
 */
export function madeRoom(b: Block, book: WorkbookModel | null, n: number, lines: readonly number[]): BookCell[] | string {
  const sheet = book?.sheets.find((x) => x.name.toLowerCase() === b.sheet.toLowerCase());
  if (sheet === undefined || n <= b.count) return [];
  const holds = (c: CellModel | undefined): c is CellModel => c !== undefined && (cellPoint(c) !== null || c.formula !== null);
  const all = sheet.cells.rowNumbers().flatMap((r) => sheet.cells.row(r).filter(holds));
  const along = (c: CellModel): number => (b.orient === "columns" ? c.at.row : c.at.col);
  const across = (c: CellModel): number => (b.orient === "columns" ? c.at.col : c.at.row);
  const end = b.start + n - 1;
  const taken = new Set([...lines, ...(b.cats === null ? [] : [b.cats])]);
  const past = all.filter((c) => along(c) >= b.start + b.count);
  const met = past.filter((c) => along(c) <= end && taken.has(across(c)));
  const other = met.find((c) => c.formula !== null || typeof cellPoint(c) !== "string" || past.some((x) => x !== c && along(x) === along(c)));
  if (other !== undefined) return `${at(b, across(other), along(other)).replaceAll("$", "")} holds "${String(cellPoint(other) ?? "")}", where its new points would go`;
  const free = Math.max(end, ...past.filter((c) => !met.includes(c)).map(along)) + 2;
  return met.map((c, k) => ({ ref: at(b, across(c), free + k), index: 0, value: cellPoint(c), xf: c.xf }));
}

/** The style a new cell takes: that of the old cell it stands for. */
function xfAt(
  book: WorkbookModel | null,
  b: Block,
  c: { row: number; col: number },
): number | undefined {
  const s = book?.sheets.find((x) => x.name.toLowerCase() === b.sheet.toLowerCase());
  return s?.cells.get(c.row, c.col)?.xf;
}

/** A series as the block is laid out for it. */
interface Laid {
  /** null: what the cell at its head holds stays, and goes along with it. */
  readonly name: string | null;
  readonly values: readonly (number | null)[];
  /** What its cells hold stays, and goes along with it, whatever the chart draws of it. */
  readonly stays?: true;
  /** The old series it is, from 0, whose cells' styles it keeps; null for a new one, which takes the first's. */
  readonly from: number | null;
}

/** How many points the block then has: a series that stays keeps every cell it had. */
export const pointsAfter = (b: Block, categories: readonly unknown[] | null, series: readonly Laid[]): number =>
  series.reduce((n, s) => Math.max(n, s.values.length, s.stays === true ? b.count : 0), categories?.length ?? 0) || b.count;

export interface BlockWrite {
  readonly cells: BookCell[];
  readonly moves: BlockMove[];
}

/**
 * The cells of the block laid out again: each category, each series' name and values, and an empty cell where the old
 * block held something the new one does not. A table over the old block takes the new one's range. Where none are
 * given, the cells of the categories stay as they are, as do those of a series that stays on its line; one that takes
 * another line brings what its cells hold. `over`: a formula in a series that stays is left to count what it does.
 */
export function blockCells(
  b: Block,
  book: WorkbookModel | null,
  categories: readonly (string | number)[] | null,
  series: readonly Laid[],
  over = false,
): BlockWrite {
  const n = pointsAfter(b, categories, series);
  const lines = linesAfter(b, series.length, book);
  const out = new Map<string, BookCell>();
  const put = (
    line: number,
    along: number,
    value: string | number | null,
    like: { row: number; col: number },
  ) => {
    const c = cell(b, line, along);
    const xf = xfAt(book, b, like);
    out.set(`${c.row}|${c.col}`, {
      ref: at(b, line, along),
      index: 0,
      value,
      ...(xf === undefined ? {} : { xf }),
    });
  };
  const blank = (line: number, along: number): void => {
    const c = cell(b, line, along);
    if (!out.has(`${c.row}|${c.col}`))
      out.set(`${c.row}|${c.col}`, { ref: at(b, line, along), index: 0, value: null });
  };
  const inCell = cellsOf(b, book);
  const held = (line: number, along: number): string | number | null => {
    const c = inCell(line, along);
    return c?.cached?.kind === "error" ? null : cellPoint(c);
  };
  const still = (line: number): Laid | undefined => {
    const s = series[lines.indexOf(line)];
    return s !== undefined && s.from !== null && b.lines[s.from] === line ? s : undefined;
  };
  // What the old block held, cleared first; the new block's cells then take their places. A formula, which may count
  // what changes, is cleared too, and so the save refused.
  if (b.cats !== null && categories !== null) for (let j = 0; j < b.count; j++) blank(b.cats, b.start + j);
  for (const line of b.lines) {
    for (let j = 0; j < b.count; j++)
      if (still(line)?.stays !== true || (!over && inCell(line, b.start + j)?.formula != null)) blank(line, b.start + j);
    if (b.head !== null && still(line)?.name !== null) blank(line, b.head);
  }
  if (b.cats !== null)
    categories?.forEach((c, j) => put(b.cats ?? 0, b.start + j, c === "" ? null : c, cell(b, b.cats ?? 0, b.start)));
  series.forEach((s, i) => {
    const line = lines[i] ?? 0;
    const old = b.lines[s.from ?? 0] ?? line;
    const stands = still(line) !== undefined;
    if (b.head !== null && !(stands && s.name === null)) put(line, b.head, s.name ?? held(old, b.head), cell(b, old, b.head));
    if (stands && s.stays === true) return;
    for (let j = 0; j < (s.stays === true ? n : s.values.length); j++)
      put(line, b.start + j, s.stays === true ? held(old, b.start + j) : (s.values[j] ?? null), cell(b, old, b.start));
  });
  const bounds = (count: number, on: readonly number[]): Area => {
    const top = b.head ?? b.start;
    const left = b.cats ?? Math.min(...on);
    const end = cell(b, Math.max(...on), b.start + Math.max(0, count - 1));
    const corner = b.orient === "columns" ? { row: top, col: left } : { row: left, col: top };
    return { top: corner.row, left: corner.col, bottom: end.row, right: end.col };
  };
  // A table over lines the chart does not read keeps its columns.
  const besides = [b.lines, lines].every((on) => Math.max(...on) - Math.min(...on) === on.length - 1);
  return {
    cells: [...out.values()],
    moves: [{ sheet: b.sheet, from: bounds(b.count, b.lines), to: bounds(n, besides ? lines : b.lines) }],
  };
}
