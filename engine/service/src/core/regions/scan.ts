// Region detection, the scan. Down the sheet, each row that heads a table starts a region: its data rows run on across
// single empty rows and section rows, and end at two empty rows or at the next table's header; the notes at its foot
// are left out; and its total rows are its last block of rows when that block starts with a row a label names a total,
// whose formulas aggregate the column above, or that alone among the rows with values is bold. A header whose rows
// below are not typed alike, but for a column in three, is no header, and the scan moves on.
import { MAX_COLS } from "@agentic-office/types";
import type { CellModel, TableModel } from "../sml/model.ts";
import { textOf } from "./grid.ts";
import { labelOnly, placeFrom, type Grid, type Line } from "./grid-rows.ts";
import { bitOf, hasWords, isAggregate, kindBit, sums, typingSeen } from "./seen.ts";
import { typingKind } from "./typing.ts";
import {
  DETECTION,
  firstColumns,
  headerRuns,
  headsNewTable,
  headsTable,
  joined,
  rowsAfter,
  tableShape,
  widened,
  type Cols,
  type RegionShape,
  type Scope,
  type Span,
} from "./detect.ts";
import { headerRows, labelRow, listRow, setApart, typedAlike } from "./label-rows.ts";

// A label that names a total or a summary row. "All TSPs" sums the carriers above it; "All other immigrants" is one
// more category, so it is no total.
export const TOTAL_LABEL: RegExp = /^(?:grand\s+)?totals?\b|^sum\b|^average\b|^all\b(?!\s+other)/iu;

const within = (cells: readonly CellModel[], c: Cols): readonly CellModel[] =>
  (cells[0]?.at.col ?? 0) >= c.left && (cells.at(-1)?.at.col ?? 0) <= c.right ? cells : cells.filter((x) => x.at.col >= c.left && x.at.col <= c.right);

/** Its first text names a total. */
function isTotalLabel(s: Scope, row: number, { count, cols, codes }: Line): boolean {
  for (let k = 0; k < count; k++)
    if (hasWords(codes[k] ?? 0)) return TOTAL_LABEL.test(textOf(s.grid.sheet.cells.get(row, cols[k] ?? 0)) ?? "");
  return false;
}

/** Its formulas aggregate the column above: SUM(D5:D211) in D212. */
function aggregates(cells: readonly CellModel[]): boolean {
  return cells.some(
    (c) =>
      c.formula !== null &&
      isAggregate(c.formula.functions) &&
      c.formula.refs.some(
        (ref) =>
          ref.kind === "range" &&
          ref.sheet === null &&
          ref.range.left <= c.at.col &&
          ref.range.right >= c.at.col &&
          ref.range.bottom < c.at.row,
      ),
  );
}

function bold(s: Scope, row: number, cols: Cols): boolean {
  const { count, xfs } = s.line(row, cols);
  for (let k = 0; k < count; k++) if (s.grid.isBold(xfs[k] ?? 0)) return true;
  return false;
}

/** `line`: the row's own between the columns. */
const isTotal = (s: Scope, row: number, line: Line, cols: Cols): boolean =>
  isTotalLabel(s, row, line) || (line.codes.some((c, k) => k < line.count && sums(c)) && aggregates(within(s.cells(row), cols)));
const isTotalRow = (s: Scope, row: number, cols: Cols): boolean => isTotal(s, row, s.line(row, cols), cols);

/**
 * After an empty row: the next table's header, or up to two title rows over it. A header set apart by its look heads
 * a table where it is as wide as the rows above it, `widest`: a narrower one is a section's heading.
 */
function nextTable(s: Scope, r: number, here: readonly CellModel[], cols: Cols, widest: number): boolean {
  let row = r;
  let cells = here;
  for (let titles = 0; labelOnly(cells) && titles < DETECTION.titleRows; titles++) {
    const [next] = rowsAfter(s, row, 1);
    if (next === undefined || next - row > 2) return false;
    row = next;
    cells = within(s.cells(next), cols);
  }
  return headsNewTable(s, row, cells) || (cells.length >= widest && setApart(s, row, cells));
}

/**
 * Past an empty row, rows as narrow as an outputs block under a table, at most half its widest row, are not its own,
 * nor are rows whose typed values are mostly of a kind no row of it has in their columns, `kinds` being those it has, a bit
 * for each.
 */
function notItsOwn(s: Scope, r: number, cols: Cols, widest: number, kinds: ReadonlyMap<number, number>): boolean {
  let row = r;
  for (let k = 0; k <= DETECTION.titleRows && labelOnly(within(s.cells(row), cols)); k++) {
    const [next] = rowsAfter(s, row, 1);
    if (next === undefined) return false;
    row = next;
  }
  const [, ...values] = within(s.cells(row), cols);
  const strange = values.filter((c) => {
    const k = typingKind(c, s.grid.styles);
    return c.formula === null && k !== "missing" && k !== "error" && ((kinds.get(c.at.col) ?? 0) & bitOf(k)) === 0;
  });
  return (values.length + 1) * 2 <= widest || strange.length * 2 > values.length;
}

/** The rows under the header that belong to it: they end at two empty rows; past an empty row, at the next table's
 * header or its title, or at rows under half as wide or of other columns; at a title with the next table's header under it, with or
 * without an empty row, as a settings block over a table ends there; and past a total and an empty row, at a row of
 * values. */
function dataRun(s: Scope, header: Span, cols: Cols): number[] {
  const rows: number[] = [];
  let prev = header.last;
  let widest = 0;
  const kinds = new Map<number, number>();
  let afterTotal = false;
  for (let at = placeFrom(s.rows, header.last + 1); at < s.rows.length; at++) {
    const r = s.rows[at] ?? 0;
    const { count, codes } = s.line(r, cols);
    if (count === 0) continue;
    const gap = r - prev - 1;
    if (gap >= DETECTION.emptyRows) break;
    const isLabel = count === 1 && hasWords(codes[0] ?? 0);
    // Past a total and an empty row, only a section heading carries the table on ("Retained surplus").
    if (afterTotal && gap > 0 && !isLabel) break;
    if ((gap > 0 || afterTotal || isLabel) && nextTable(s, r, within(s.cells(r), cols), cols, widest)) break;
    if (gap > 0 && rows.length > 0 && notItsOwn(s, r, cols, widest, kinds)) break;
    rows.push(r);
    const line = s.line(r, cols);
    for (let k = 0; k < line.count; k++) {
      const [col, bit] = [line.cols[k] ?? 0, kindBit(line.codes[k] ?? 0)];
      const had = kinds.get(col) ?? 0;
      if ((had & bit) === 0) kinds.set(col, had | bit);
    }
    widest = Math.max(widest, count);
    afterTotal = isTotal(s, r, line, cols);
    prev = r;
  }
  return rows;
}

/** A note at the foot: one text cell in the first column, or text in columns that hold numbers above it. */
function isNote(
  s: Scope,
  row: readonly CellModel[],
  numeric: ReadonlySet<number>,
  left: number,
): boolean {
  if (row.length === 1 && row[0]?.at.col === left && textOf(row[0]) !== null) return true;
  const texts = row.filter((c) => typingKind(c, s.grid.styles) === "text" && numeric.has(c.at.col));
  return row.length >= 2 && texts.length * 2 > row.length;
}

function numericColumns(s: Scope, rows: readonly number[], cols: Cols): Set<number> {
  const n = new Map<number, number>();
  const all = new Map<number, number>();
  for (const r of rows) {
    const line = s.line(r, cols);
    for (let i = 0; i < line.count; i++) {
      const [col, k] = [line.cols[i] ?? 0, typingSeen(line.codes[i] ?? 0)];
      if (k === "missing") continue;
      all.set(col, (all.get(col) ?? 0) + 1);
      if (k === "number" || k === "date") n.set(col, (n.get(col) ?? 0) + 1);
    }
  }
  return new Set([...n].filter(([col, k]) => k * 2 > (all.get(col) ?? 0)).map(([col]) => col));
}

function trimNotes(s: Scope, rows: readonly number[], cols: Cols): number[] {
  const out = [...rows];
  const numeric = numericColumns(s, rows, cols);
  while (out.length > 1 && isNote(s, within(s.cells(out.at(-1) ?? 0), cols), numeric, cols.left))
    out.pop();
  return out;
}

/** The last row, when it alone among the rows with values is bold. */
function boldLast(s: Scope, rows: readonly number[], cols: Cols): number {
  const valued = rows.flatMap((r, k) => (s.line(r, cols).count > 1 ? [k] : []));
  const last = valued.at(-1);
  if (last === undefined || last !== rows.length - 1 || valued.length < 2) return -1;
  const boldRows = valued.filter((k) => bold(s, rows[k] ?? 0, cols));
  return boldRows.length === 1 && boldRows[0] === last ? last : -1;
}

// Where the total rows start in `rows`, or -1: in the last block of rows, the first total row after some data, among
// the last DETECTION.totalRows, with no section row after it. A plain "Total expenses" before a bold last row closes
// a section, and the bold row alone is the total ("Budgetary balance").
function totalStart(s: Scope, rows: readonly number[], cols: Cols): number {
  let block = rows.length - 1;
  while (block > 0 && (rows[block] ?? 0) - (rows[block - 1] ?? 0) === 1) block--;
  const section = (k: number): boolean => s.line(rows[k] ?? 0, cols).count === 1;
  const plain = (k: number): boolean => !bold(s, rows[k] ?? 0, cols);
  for (let k = Math.max(block, 1, rows.length - DETECTION.totalRows); k < rows.length; k++) {
    if (!isTotalRow(s, rows[k] ?? 0, cols)) continue;
    let clean = true;
    for (let j = k; j < rows.length; j++) if (section(j)) clean = false;
    if (!clean) continue;
    const alone = boldLast(s, rows, cols);
    return alone > k && plain(k) ? alone : k;
  }
  return boldLast(s, rows, cols);
}

/** The columns that hold a cell of the header or the rows: a merge widens the header's runs, not the region. */
function filledSpan(s: Scope, header: Span, rows: readonly number[], cols: Cols): Cols {
  let left = cols.right;
  let right = cols.left;
  const widen = (r: number): void => {
    const line = s.line(r, cols);
    if (line.count === 0) return;
    left = Math.min(left, line.cols[0] ?? left);
    right = Math.max(right, line.cols[line.count - 1] ?? right);
  };
  for (const r of rows) widen(r);
  for (let r = header.first; r <= header.last; r++) widen(r);
  return right >= left ? { left, right } : cols;
}

/** The region a header row starts, or null when the rows below it do not make one. */
function regionAt(s: Scope, row: number): RegionShape | null {
  const header = headerRows(s, row);
  const runs = headerRuns(s, header);
  const looked = firstColumns(s, header, runs);
  const first = dataRun(s, header, looked);
  const cols = widened(s, joined(s, runs, first), first);
  if (cols.right - cols.left < 1) return null;
  const run = cols.left === looked.left && cols.right === looked.right ? first : dataRun(s, header, cols);
  const rows = trimNotes(s, run, cols);
  if (rows.length === 0 || !typedAlike(s, header, rows, cols)) return null;
  const used = filledSpan(s, header, rows, cols);
  const t = totalStart(s, rows, cols);
  const data = t < 0 ? rows : rows.slice(0, t);
  const top = data[0];
  const last = data.at(-1);
  if (top === undefined || last === undefined) return null;
  return {
    source: "detected",
    header,
    data: { first: top, last },
    totals: t < 0 ? null : { first: rows[t] ?? last, last: rows.at(-1) ?? last },
    ...used,
    table: null,
  };
}

const ALL: Cols = { left: 1, right: MAX_COLS };
const ends = (t: RegionShape): Span => ({ first: t.header?.first ?? t.data.first, last: t.totals?.last ?? t.data.last });
const isOver = (t: RegionShape, row: number): boolean => row >= ends(t).first && row <= ends(t).last;

/** A scope of the sheet's filled cells outside the given shapes, in the columns of `band` where one is given. */
export function scopeOf(g: Grid, taken: readonly RegionShape[], band: Cols | null = null): Scope {
  const s = seenOutside(g, taken, band);
  return { ...s, rows: taken.length === 0 && band === null ? g.rows : g.rows.filter((r) => s.line(r, ALL).count > 0) };
}

/** The scope `s` of what is outside the shapes, once `more` is found: only the rows of that hold less. */
function scopeLess(s: Scope, taken: readonly RegionShape[], more: RegionShape, band: Cols | null): Scope {
  const less = seenOutside(s.grid, [...taken, more], band);
  const [from, to] = [placeFrom(s.rows, ends(more).first), placeFrom(s.rows, ends(more).last + 1)];
  return { ...less, rows: [...s.rows.slice(0, from), ...s.rows.slice(from, to).filter((r) => less.line(r, ALL).count > 0), ...s.rows.slice(to)] };
}

function seenOutside(g: Grid, taken: readonly RegionShape[], band: Cols | null): Pick<Scope, "grid" | "cells" | "line"> {
  const { left, right } = band ?? ALL;
  return {
    grid: g,
    cells(row) {
      const over = taken.filter((t) => isOver(t, row));
      const all = g.filled(row);
      return over.length === 0 && band === null ? all : all.filter((c) => c.at.col >= left && c.at.col <= right && !over.some((t) => c.at.col >= t.left && c.at.col <= t.right));
    },
    line(row, cols) {
      const line = g.line(row, Math.max(left, cols.left), Math.min(right, cols.right));
      for (const t of taken) {
        if (line.count === 0 || !isOver(t, row)) continue;
        let kept = 0;
        for (let k = 0; k < line.count; k++) {
          const col = line.cols[k] ?? 0;
          if (col >= t.left && col <= t.right) continue;
          line.cols[kept] = col;
          line.codes[kept] = line.codes[k] ?? 0;
          line.xfs[kept++] = line.xfs[k] ?? 0;
        }
        line.count = kept;
      }
      return line;
    },
  };
}

/** The columns of a scope in runs, parted by a column with nothing in any of its rows. */
function bandsOf(s: Scope): Cols[] {
  const held = new Set<number>();
  for (const r of s.rows) {
    const { count, cols } = s.line(r, ALL);
    for (let k = 0; k < count; k++) held.add(cols[k] ?? 0);
  }
  const out: { left: number; right: number }[] = [];
  for (const col of [...held].sort((a, b) => a - b)) {
    const last = out.at(-1);
    if (last !== undefined && last.right === col - 1) last.right = col;
    else out.push({ left: col, right: col });
  }
  return out;
}

/**
 * Every region shape of a sheet: its tables, then the regions the scan finds around them, top to bottom, then those it
 * finds in what is left where an empty column parts it: a figure beside a list's headings makes them no less headings.
 */
export function regionShapes(g: Grid, tables: readonly TableModel[]): RegionShape[] {
  const own = tables.map(tableShape);
  // What a pivot table shows beside a list is none of the list's columns: the list is found without it.
  const drawn = g.sheet.cells.parts.some((p) => p.isPlain !== true && p.rowNumbers().some((r) => g.filled(r).some(isDrawn)));
  const shapes = scanned(g, drawn ? scanned(withoutDrawn(g), own) : own);
  const bands = bandsOf(scopeOf(g, shapes));
  return bands.length < 2 ? shapes : bands.reduce((found, b) => (b.right > b.left ? scanned(g, found, b) : found), shapes);
}

/** Whether Excel draws a cell as a part of a pivot table. */
const isDrawn = (c: CellModel): boolean => c.role === "pivot_cell";
/** The grid without the cells of pivot tables. */
function withoutDrawn(g: Grid): Grid {
  const own = (row: number): CellModel[] => g.filled(row).filter((c) => !isDrawn(c));
  return {
    sheet: g.sheet,
    styles: g.styles,
    rows: g.rows.filter((r) => own(r).length > 0),
    filled: own,
    line(row, left, right) {
      const drawn = new Set(g.filled(row).filter(isDrawn).map((c) => c.at.col));
      const line = g.line(row, left, right);
      let kept = 0;
      for (let k = 0; k < line.count; k++) {
        const col = line.cols[k] ?? 0;
        if (drawn.has(col)) continue;
        line.cols[kept] = col;
        line.codes[kept] = line.codes[k] ?? 0;
        line.xfs[kept++] = line.xfs[k] ?? 0;
      }
      line.count = kept;
      return line;
    },
    isBold: (xf) => g.isBold(xf),
    merged: (row, col) => g.merged(row, col),
    counting: g.counting,
  };
}

/** The shapes and those the scan finds beside them, in the columns of `band` where one is given. */
function scanned(g: Grid, found: readonly RegionShape[], band: Cols | null = null): RegionShape[] {
  const shapes = [...found];
  let scope = scopeOf(g, shapes, band);
  let k = 0;
  while (k < scope.rows.length) {
    const row = scope.rows[k] ?? 0;
    const heads = headsTable(scope, row) && !labelRow(scope, row) && !listRow(scope, row);
    const region = heads ? regionAt(scope, row) : null;
    if (region === null) {
      k++;
      continue;
    }
    scope = scopeLess(scope, shapes, region, band);
    shapes.push(region);
    k = placeFrom(scope.rows, row + 1);
  }
  return shapes;
}
