// Lists that stand side by side in the same rows, as a block of settings past an empty column beside a table: which
// columns are each one's own, and where each of them ends.
import { type Area } from "@agentic-office/types";
import type { CellModel, Region, SheetModel, WorkbookModel } from "../sml/index.ts";
import { isFilled } from "./grid.ts";
import { typingKind } from "./grid-rows.ts";
import { regionsOf } from "./regions.ts";
import { TOTAL_LABEL } from "./scan.ts";
import { shownText } from "./shown.ts";

/** The rows and columns of a region or a block, and its data rows. */
export interface Rows extends Area {
  readonly data: { readonly first: number; readonly last: number };
}

/** One of two lists or more that share a block's rows. */
export interface SideList {
  readonly left: number;
  readonly right: number;
  /** The last row of its own data. One of its rows may be empty, as where a row was put in for the list beside it. */
  readonly end: number;
  /** Its last row, its total where it has one. */
  readonly last: number;
  /** Its last row is its total, under which no row of its own goes. */
  readonly totalled: boolean;
}

const rowsFrom = (first: number, last: number): number[] => Array.from({ length: Math.max(0, last - first + 1) }, (_, k) => first + k);

/** So many of a column's formulas say whether its rows are those of the columns beside it. */
const SAMPLE = 50;
/** Whether the formulas of one of these columns read `cols` in their own row, most of them: the two are one list's then. */
function readsRows(s: SheetModel, { data }: Rows, own: readonly number[], cols: readonly number[]): boolean {
  return own.some((col) => {
    let [reads, all] = [0, 0];
    for (let row = data.first; row <= data.last && all < SAMPLE; row++) {
      const f = s.cells.get(row, col)?.formula;
      if (f == null) continue;
      all++;
      if (f.refs.some((x) => (x.kind === "cell" || x.kind === "range") && (x.sheet === null || x.sheet === s.key) && !x.absolute[2] && x.range.bottom === row && cols.some((c) => x.range.left <= c && c <= x.range.right))) reads++;
    }
    // A lone one may read what happens to stand beside it.
    return reads * 2 >= all && reads > (data.last > data.first ? 1 : 0);
  });
}

/**
 * The columns of each table in a region. Past a column with nothing in any row a table of its own begins, where it begins
 * with its rows' names or days, or with what the first table begins with, or where it ends on another row; other figures
 * there are more of the same rows', as is whatever stands in rows that read each other's.
 */
export function tablesIn(s: SheetModel, model: WorkbookModel, r: Rows): number[][] {
  const rows = rowsFrom(r.top, r.bottom);
  const runs: number[][] = [];
  for (let col = r.left; col <= r.right; col++) {
    if (!rows.some((row) => isFilled(s.cells.get(row, col)))) runs.push([]);
    else (runs.at(-1) ?? runs[runs.push([]) - 1])?.push(col);
  }
  const data = rowsFrom(r.data.first, r.data.last);
  /** What all of a column holds; null for a mix, and for nothing. */
  const kindOf = (col: number): string | null => {
    const kinds = new Set(data.flatMap((row) => { const c = s.cells.get(row, col); return c === undefined || !isFilled(c) ? [] : [typingKind(c, model.styles)]; }));
    return kinds.size === 1 ? ([...kinds][0] ?? null) : null;
  };
  const endOf = (cols: readonly number[]): number => data.findLast((row) => cols.some((col) => isFilled(s.cells.get(row, col)))) ?? 0;
  const tables: number[][] = [];
  for (const run of runs) {
    const [first] = run;
    const last = tables.at(-1);
    if (first === undefined) continue;
    const isOwn = (before: readonly number[]): boolean => {
      const kind = kindOf(first);
      return kind === "text" || kind === "date" || (kind !== null && kind === kindOf(before[0] ?? first)) || endOf(run) !== endOf(before);
    };
    if (last === undefined || (run.length > 1 && isOwn(last))) tables.push([...run]);
    else last.push(...run);
  }
  for (let j = 1; j < tables.length; j++) {
    const own = tables[j] ?? [];
    const i = tables.findIndex((cols, k) => k < j && (readsRows(s, r, own, cols) || readsRows(s, r, cols, own)));
    if (i < 0) continue;
    tables.splice(i, j - i + 1, tables.slice(i, j + 1).flat());
    j = i;
  }
  return tables;
}

/** Functions that make one figure of the rows over them. */
const OVER_ALL = /^=(?:SUM|SUBTOTAL|AGGREGATE|AVERAGE|COUNT|COUNTA|MAX|MIN|MEDIAN|PRODUCT)\(/iu;

/** Whether a row of a list from row `first` to `end` is its total by what it holds, where no word says so: each cell a figure of the rows over it. */
export function sumsUp(sheet: SheetModel, row: number, first: number, end: number, cols: readonly number[]): boolean {
  const held = cols.flatMap((col) => sheet.cells.get(row, col) ?? []).filter(isFilled);
  return (
    row - first > 1 &&
    held.length > 0 &&
    held.length < cols.length &&
    held.every((c) => c.input.kind === "formula" && OVER_ALL.test(c.input.text) && c.formula?.refs.some((r) => r.kind === "range" && r.sheet === null && r.range.left === c.at.col && r.range.right === c.at.col && r.range.top <= first && (r.range.bottom === end || r.range.bottom === row - 1)) === true)
  );
}

/** The lists side by side in a block's rows, from the left; none where it is one list. */
export function sideLists(s: SheetModel, model: WorkbookModel, b: Rows): SideList[] {
  const tables = tablesIn(s, model, b);
  if (tables.length < 2) return [];
  return tables.map((cols) => {
    const held = (row: number): CellModel[] => cols.flatMap((col) => s.cells.get(row, col) ?? []).filter(isFilled);
    const { first } = b.data;
    let [end, total]: [number, number | null] = [first, null];
    for (let row = first + 1; row <= b.bottom && total === null; row++) {
      const [label, ...more] = held(row);
      if (label === undefined) continue;
      if (TOTAL_LABEL.test(shownText(label, model).shown) || sumsUp(s, row, first, end, cols)) total = row;
      // A lone word some rows under it is no row of its own.
      else if (row === end + 1 || more.length > 0) end = row;
      else break;
    }
    return { left: cols[0] ?? b.left, right: cols.at(-1) ?? b.right, end, last: total ?? end, totalled: total !== null };
  });
}

/** The lists side by side in a region's rows, also one to its right that is too short to be of the region; none where it is one list. */
export function listsIn(s: SheetModel, model: WorkbookModel, r: Region): SideList[] {
  const { headerRow, range, data } = r;
  if (r.source !== "detected") return [];
  let { right } = range;
  if (headerRow !== null) {
    const others = regionsOf(s, model).filter((o) => o !== r && o.range.top <= range.bottom && range.top <= o.range.bottom);
    const heads = s.cells.row(headerRow).filter((c) => c.at.col > range.right && isFilled(c) && !others.some((o) => o.range.left <= c.at.col && c.at.col <= o.range.right)).map((c) => c.at.col);
    for (const col of heads) if (heads.includes(col - 1) && isFilled(s.cells.get(data.first, col - 1))) right = col;
  }
  return sideLists(s, model, { ...range, right, data });
}

/** The region with those of its lists alone, as one that holds no other. */
export function narrowed(r: Region, lists: readonly Pick<SideList, "left" | "right" | "end" | "last">[]): Region {
  const [left, right] = [Math.min(...lists.map((l) => l.left)), Math.max(...lists.map((l) => l.right))];
  return {
    id: r.id,
    sheet: r.sheet,
    range: { ...r.range, left, right, bottom: Math.max(...lists.map((l) => l.last)) },
    source: r.source,
    get confidence() {
      return r.confidence;
    },
    title: r.title,
    headerRow: r.headerRow,
    data: { first: r.data.first, last: Math.max(...lists.map((l) => l.end)) },
    totalRow: lists.find((l) => l.last > l.end)?.last ?? null,
    get keyColumn() {
      return r.keyColumn;
    },
    get labelColumns() {
      return r.labelColumns;
    },
    get columns() {
      return r.columns.filter((p) => lists.some((l) => l.left <= p.col && p.col <= l.right));
    },
  };
}
