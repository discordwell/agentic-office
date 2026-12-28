// Region detection, the scan. Down the sheet, each row that heads a table starts a region: its data rows run on across
// single empty rows and section rows, and end at two empty rows or at the next table's header; the notes at its foot
// are left out; and its total rows are its last block of rows when that block starts with a row a label names a total,
// whose formulas aggregate the column above, or that alone among the rows with values is bold. A header whose rows
// below are not typed alike, but for a column in three, is no header, and the scan moves on.
import type { CellModel, TableModel } from "../sml/model.ts";
import { textOf } from "./grid.ts";
import { labelOnly, typingKind, type Grid } from "./grid-rows.ts";
import {
  DETECTION,
  firstColumns,
  headerRuns,
  headsNewTable,
  headsTable,
  joined,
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
const AGGREGATES = new Set([
  "SUM",
  "SUBTOTAL",
  "AVERAGE",
  "COUNT",
  "COUNTA",
  "MIN",
  "MAX",
  "AGGREGATE",
]);

const within = (cells: readonly CellModel[], c: Cols): readonly CellModel[] =>
  (cells[0]?.at.col ?? 0) >= c.left && (cells.at(-1)?.at.col ?? 0) <= c.right ? cells : cells.filter((x) => x.at.col >= c.left && x.at.col <= c.right);

function isTotalLabel(cells: readonly CellModel[]): boolean {
  const label = cells.map(textOf).find((t) => t !== null);
  return label !== undefined && label !== null && TOTAL_LABEL.test(label);
}

/** Its formulas aggregate the column above: SUM(D5:D211) in D212. */
function aggregates(cells: readonly CellModel[]): boolean {
  return cells.some(
    (c) =>
      c.formula !== null &&
      c.formula.functions.some((f) => AGGREGATES.has(f)) &&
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

function bold(s: Scope, cells: readonly CellModel[]): boolean {
  return cells.some((c) => s.grid.styles.classOf(c.xf)?.font.bold === true);
}

const isTotalRow = (cells: readonly CellModel[]): boolean =>
  isTotalLabel(cells) || aggregates(cells);

/**
 * After an empty row: the next table's header, or up to two title rows over it. A header set apart by its look heads
 * a table where it is as wide as the rows above it, `widest`: a narrower one is a section's heading.
 */
function nextTable(s: Scope, r: number, here: readonly CellModel[], cols: Cols, widest: number): boolean {
  let row = r;
  let cells = here;
  for (let titles = 0; labelOnly(cells) && titles < DETECTION.titleRows; titles++) {
    const next = s.rows.find((x) => x > row);
    if (next === undefined || next - row > 2) return false;
    row = next;
    cells = within(s.cells(next), cols);
  }
  return headsNewTable(s, row, cells) || (cells.length >= widest && setApart(s, row, cells));
}

/**
 * Past an empty row, rows as narrow as an outputs block under a table, at most half its widest row, are not its own,
 * nor are rows whose typed values are mostly of a kind no row of it has in their columns, `kinds` being those it has.
 */
function notItsOwn(s: Scope, r: number, cols: Cols, widest: number, kinds: ReadonlyMap<number, ReadonlySet<string>>): boolean {
  let row = r;
  for (let k = 0; k <= DETECTION.titleRows && labelOnly(within(s.cells(row), cols)); k++) {
    const next = s.rows.find((x) => x > row);
    if (next === undefined) return false;
    row = next;
  }
  const [, ...values] = within(s.cells(row), cols);
  const strange = values.filter((c) => {
    const k = typingKind(c, s.grid.styles);
    return c.formula === null && k !== "missing" && k !== "error" && kinds.get(c.at.col)?.has(k) !== true;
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
  const kinds = new Map<number, Set<string>>();
  for (const r of s.rows) {
    if (r <= header.last) continue;
    const here = within(s.cells(r), cols);
    if (here.length === 0) continue;
    const gap = r - prev - 1;
    if (gap >= DETECTION.emptyRows) break;
    const afterTotal = rows.length > 0 && isTotalRow(within(s.cells(prev), cols));
    // Past a total and an empty row, only a section heading carries the table on ("Retained surplus").
    if (afterTotal && gap > 0 && !labelOnly(here)) break;
    if ((gap > 0 || afterTotal || labelOnly(here)) && nextTable(s, r, here, cols, widest)) break;
    if (gap > 0 && rows.length > 0 && notItsOwn(s, r, cols, widest, kinds)) break;
    rows.push(r);
    for (const c of here)
      kinds.set(c.at.col, (kinds.get(c.at.col) ?? new Set()).add(typingKind(c, s.grid.styles)));
    widest = Math.max(widest, here.length);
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
  for (const r of rows)
    for (const c of within(s.cells(r), cols)) {
      const k = typingKind(c, s.grid.styles);
      if (k === "missing") continue;
      all.set(c.at.col, (all.get(c.at.col) ?? 0) + 1);
      if (k === "number" || k === "date") n.set(c.at.col, (n.get(c.at.col) ?? 0) + 1);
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
  const valued = rows.flatMap((r, k) => (within(s.cells(r), cols).length > 1 ? [k] : []));
  const last = valued.at(-1);
  if (last === undefined || last !== rows.length - 1 || valued.length < 2) return -1;
  const boldRows = valued.filter((k) => bold(s, within(s.cells(rows[k] ?? 0), cols)));
  return boldRows.length === 1 && boldRows[0] === last ? last : -1;
}

// Where the total rows start in `rows`, or -1: in the last block of rows, the first total row after some data, among
// the last DETECTION.totalRows, with no section row after it. A plain "Total expenses" before a bold last row closes
// a section, and the bold row alone is the total ("Budgetary balance").
function totalStart(s: Scope, rows: readonly number[], cols: Cols): number {
  let block = rows.length - 1;
  while (block > 0 && (rows[block] ?? 0) - (rows[block - 1] ?? 0) === 1) block--;
  const section = (k: number): boolean => within(s.cells(rows[k] ?? 0), cols).length === 1;
  const plain = (k: number): boolean => !bold(s, within(s.cells(rows[k] ?? 0), cols));
  for (let k = Math.max(block, 1, rows.length - DETECTION.totalRows); k < rows.length; k++) {
    if (!isTotalRow(within(s.cells(rows[k] ?? 0), cols))) continue;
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
  const all = [...rows];
  for (let r = header.first; r <= header.last; r++) all.push(r);
  for (const r of all)
    for (const c of within(s.cells(r), cols)) {
      left = Math.min(left, c.at.col);
      right = Math.max(right, c.at.col);
    }
  return right >= left ? { left, right } : cols;
}

/** The region a header row starts, or null when the rows below it do not make one. */
function regionAt(s: Scope, row: number): RegionShape | null {
  const header = headerRows(s, row);
  const runs = headerRuns(s, header);
  const first = dataRun(s, header, firstColumns(s, header, runs));
  const cols = widened(s, joined(s, runs, first), first);
  if (cols.right - cols.left < 1) return null;
  const rows = trimNotes(s, dataRun(s, header, cols), cols);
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

/** A scope of the sheet's filled cells outside the given shapes. */
export function scopeOf(g: Grid, taken: readonly RegionShape[]): Scope {
  if (taken.length === 0) return { grid: g, rows: g.rows, cells: (row) => g.filled(row) };
  const cache = new Map<number, readonly CellModel[]>();
  const cells = (row: number): readonly CellModel[] => {
    let v = cache.get(row);
    if (v === undefined) {
      const over = taken.filter((t) => row >= (t.header?.first ?? t.data.first) && row <= (t.totals?.last ?? t.data.last));
      const all = g.filled(row);
      v = over.length === 0 ? all : all.filter((c) => !over.some((t) => c.at.col >= t.left && c.at.col <= t.right));
      cache.set(row, v);
    }
    return v;
  };
  return { grid: g, rows: g.rows.filter((r) => cells(r).length > 0), cells };
}

/** The columns of a scope in runs, parted by a column with nothing in any of its rows. */
function bandsOf(s: Scope): Cols[] {
  const held = new Set(s.rows.flatMap((r) => s.cells(r).map((c) => c.at.col)));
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
  const drawn = g.rows.some((r) => g.filled(r).some(isDrawn));
  const shapes = scanned(g, drawn ? scanned(withoutDrawn(g), own) : own);
  const bands = bandsOf(scopeOf(g, shapes));
  return bands.length < 2 ? shapes : bands.reduce((found, b) => (b.right > b.left ? scanned(g, found, b) : found), shapes);
}

/** Whether Excel draws a cell as a part of a pivot table. */
const isDrawn = (c: CellModel): boolean => c.role === "pivot_cell";
/** The grid without the cells of pivot tables. */
function withoutDrawn(g: Grid): Grid {
  const cells = new Map(g.rows.map((r) => [r, g.filled(r).filter((c) => !isDrawn(c))] as const));
  return { sheet: g.sheet, styles: g.styles, rows: g.rows.filter((r) => (cells.get(r)?.length ?? 0) > 0), filled: (row) => cells.get(row) ?? [], merged: (row, col) => g.merged(row, col), counting: g.counting };
}

/** The shapes and those the scan finds beside them, in the columns of `band` where one is given. */
function scanned(g: Grid, found: readonly RegionShape[], band: Cols | null = null): RegionShape[] {
  const shapes = [...found];
  const left = (): Scope => {
    const s = scopeOf(g, shapes);
    if (band === null) return s;
    const cells = (row: number): readonly CellModel[] => within(s.cells(row), band);
    return { grid: g, rows: s.rows.filter((r) => cells(r).length > 0), cells };
  };
  let scope = left();
  let k = 0;
  while (k < scope.rows.length) {
    const row = scope.rows[k] ?? 0;
    const heads = headsTable(scope, row) && !labelRow(scope, row) && !listRow(scope, row);
    const region = heads ? regionAt(scope, row) : null;
    if (region === null) {
      k++;
      continue;
    }
    shapes.push(region);
    scope = left();
    k = scope.rows.findIndex((r) => r > row);
    if (k < 0) break;
  }
  return shapes;
}
