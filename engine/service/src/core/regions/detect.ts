// Region detection, the header half. A header row is a row of at least two headings, or one heading over a column of
// numbers with labels to its left, over rows whose columns are each typed alike; the heading rows directly under it
// that head numbers join it, as two-row headers do. Its columns are the header's, merges widened, and the data's
// beside them. The thresholds are inferred.
import type { CellModel, TableModel } from "../sml/model.ts";
import { isTextHeading } from "./grid.ts";
import { allHeadings, typingKind, type Grid } from "./grid-rows.ts";

/** Inferred thresholds. */
export const DETECTION = {
  /** A column is typed alike when this share of its cells holds one kind. */
  typedShare: 0.8,
  /** A region is high confidence with at least this many data rows. */
  highRows: 3,
  /** Header rows at most. */
  headerRows: 3,
  /** Filled rows below a heading row looked at for the numbers it heads, and for the data's columns. */
  lookahead: 5,
  dataLookahead: 10,
  /** Empty rows in a row that end a region. */
  emptyRows: 2,
  /** Total rows at most, at a region's foot. */
  totalRows: 4,
  /** Title rows at most between one table and the next one's header. */
  titleRows: 2,
} as const;

export interface Span {
  readonly first: number;
  readonly last: number;
}
/** A region's lines and columns before its profiles. */
export interface RegionShape {
  readonly source: "excel_table" | "detected" | "form";
  readonly header: Span | null;
  readonly data: Span;
  readonly totals: Span | null;
  readonly left: number;
  readonly right: number;
  readonly table: TableModel | null;
}

/** The cells a scan sees: a sheet's filled cells less those of its tables and of regions found already. */
export interface Scope {
  readonly grid: Grid;
  /** Filled rows, ascending. */
  readonly rows: readonly number[];
  cells(row: number): readonly CellModel[];
}

export function tableShape(t: TableModel): RegionShape {
  const top = t.range.top + (t.header ? 1 : 0);
  const bottom = t.range.bottom - (t.totals ? 1 : 0);
  return {
    source: "excel_table",
    header: t.header ? { first: t.range.top, last: t.range.top } : null,
    data: { first: top, last: Math.max(top, bottom) },
    totals: t.totals ? { first: t.range.bottom, last: t.range.bottom } : null,
    left: t.range.left,
    right: t.range.right,
    table: t,
  };
}

const NUMERIC = new Set(["number", "date", "bool"]);

/** The filled rows after `row`, at most n. */
export function rowsAfter(s: Scope, row: number, n: number): number[] {
  const out: number[] = [];
  for (const r of s.rows) {
    if (r <= row) continue;
    out.push(r);
    if (out.length >= n) break;
  }
  return out;
}

function numbersBelow(s: Scope, cols: ReadonlySet<number>, after: number): boolean {
  return rowsAfter(s, after, DETECTION.lookahead).some((r) =>
    s.cells(r).some((c) => cols.has(c.at.col) && NUMERIC.has(typingKind(c, s.grid.styles))),
  );
}

/** A row of at least two headings, or of one heading over the numbers of a column with labels to its left. */
export function headsTable(s: Scope, row: number): boolean {
  const here = s.cells(row);
  if (allHeadings(s.grid, here, 2)) return true;
  const only = here[0];
  if (here.length !== 1 || only === undefined || !allHeadings(s.grid, here, 1)) return false;
  const next = rowsAfter(s, row, 1)[0];
  if (next === undefined || next - row > 2) return false;
  const below = s.cells(next);
  return (
    below.some((c) => c.at.col < only.at.col) &&
    below.some((c) => c.at.col === only.at.col && typingKind(c, s.grid.styles) === "number")
  );
}

/** A row of headings after an empty row, or after a total, that heads numbers: the next table's header. */
export function headsNewTable(s: Scope, row: number, here: readonly CellModel[]): boolean {
  return allHeadings(s.grid, here, 2) && numbersBelow(s, new Set(here.map((c) => c.at.col)), row);
}

/** The header rows from `row`: it, then each next row of headings that heads numbers. */
export function headerRows(s: Scope, row: number): Span {
  let last = row;
  const left = Math.min(...s.cells(row).map((c) => c.at.col));
  while (last - row + 1 < DETECTION.headerRows) {
    const next = last + 1;
    const here = s.cells(next);
    const first = here[0];
    if (first === undefined || !here.every((c) => isTextHeading(c, s.grid.styles))) break;
    if (here.length === 1 && first.at.col <= left) break;
    if (!numbersBelow(s, new Set(here.map((c) => c.at.col)), next)) break;
    last = next;
  }
  return { first: row, last };
}

function headerColumns(s: Scope, header: Span): Set<number> {
  const cols = new Set<number>();
  for (let r = header.first; r <= header.last; r++)
    for (const c of s.cells(r)) {
      cols.add(c.at.col);
      const m = s.grid.sheet.merges.find((x) => x.top === r && x.left === c.at.col);
      if (m !== undefined) for (let k = m.left; k <= m.right; k++) cols.add(k);
    }
  return cols;
}

export interface Cols {
  readonly left: number;
  readonly right: number;
}

/** The header's runs of columns, merges widened, left to right. */
export function headerRuns(s: Scope, header: Span): Cols[] {
  const cols = [...headerColumns(s, header)].sort((a, b) => a - b);
  const runs: { left: number; right: number }[] = [];
  for (const c of cols) {
    const last = runs.at(-1);
    if (last !== undefined && c === last.right + 1) last.right = c;
    else runs.push({ left: c, right: c });
  }
  return runs;
}

/** The share of the rows with a cell in columns left..right. */
function share(s: Scope, rows: readonly number[], left: number, right: number): number {
  if (rows.length === 0) return 0;
  const hit = rows.filter((r) =>
    s.cells(r).some((c) => c.at.col >= left && c.at.col <= right),
  ).length;
  return hit / rows.length;
}

// A column beside the header joins when half the data rows fill it; a label column may sit one empty column left of
// the header, as a stub column does. Inferred from published government tables.
const JOIN_SHARE = 0.5;

/** The columns beside `c` that half the rows fill. */
export function widened(s: Scope, c: Cols, rows: readonly number[]): Cols {
  let { left, right } = c;
  for (;;) {
    if (left > 1 && share(s, rows, left - 1, left - 1) >= JOIN_SHARE) left--;
    else if (
      left > 2 &&
      share(s, rows, left - 1, left - 1) === 0 &&
      share(s, rows, left - 2, left - 2) >= JOIN_SHARE
    )
      left -= 2;
    else break;
  }
  while (share(s, rows, right + 1, right + 1) >= JOIN_SHARE) right++;
  return { left, right };
}

/** The first run, then each run after it that half the data rows reach, with every column between. */
export function joined(s: Scope, runs: readonly Cols[], rows: readonly number[]): Cols {
  const first = runs[0] ?? { left: 1, right: 1 };
  let right = first.right;
  for (const run of runs.slice(1)) {
    if (share(s, rows, run.left, run.right) < JOIN_SHARE) break;
    right = run.right;
  }
  return { left: first.left, right };
}

/** The columns a first look gives: the header's runs from the first, widened by the next rows. */
export function firstColumns(s: Scope, header: Span, runs: readonly Cols[]): Cols {
  const first = runs[0] ?? { left: 1, right: 1 };
  const all = { left: first.left, right: runs.at(-1)?.right ?? first.right };
  return widened(s, all, rowsAfter(s, header.last, DETECTION.dataLookahead));
}

/** Each column's cells over the rows hold one kind in DETECTION.typedShare of them; marks and errors left out. */
export function typedAlike(
  s: Scope,
  rows: readonly number[],
  left: number,
  right: number,
): boolean {
  const kinds = new Map<number, Map<string, number>>();
  for (const r of rows)
    for (const c of s.cells(r)) {
      if (c.at.col < left || c.at.col > right) continue;
      const k = typingKind(c, s.grid.styles);
      if (k === "missing" || k === "error") continue;
      const m = kinds.get(c.at.col) ?? new Map<string, number>();
      m.set(k, (m.get(k) ?? 0) + 1);
      kinds.set(c.at.col, m);
    }
  for (const m of kinds.values()) {
    const all = [...m.values()].reduce((a, b) => a + b, 0);
    if (all >= 2 && Math.max(...m.values()) < DETECTION.typedShare * all) return false;
  }
  return true;
}
