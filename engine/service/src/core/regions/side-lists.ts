// Lists that stand side by side in the same rows, as a block of settings past an empty column beside a table: which
// columns are each one's own, and where each of them ends.
import { type Area } from "@agentic-office/types";
import type { CellModel, Region, SheetModel, WorkbookModel } from "../sml/index.ts";
import { isFilled } from "./grid.ts";
import { regionsOf } from "./regions.ts";
import { TOTAL_LABEL } from "./scan.ts";
import { shownText } from "./shown.ts";
import { tiesOn } from "./tied.ts";
import { typingKind } from "./typing.ts";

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
 * The columns of each table in a region. Past a column with nothing in any row a table of its own begins, also of one
 * column. The rows go on past it where formulas read each other's, where something else takes both together (tied.ts), and
 * in a table laid out with empty columns between its own: figures that end on the same row follow names or days alone, or
 * follow twice.
 */
export function tablesIn(s: SheetModel, model: WorkbookModel, r: Rows): number[][] {
  const rows = rowsFrom(r.top, r.bottom);
  const runs: number[][] = [[]];
  for (let col = r.left; col <= r.right; col++) {
    if (rows.some((row) => isFilled(s.cells.get(row, col)))) runs.at(-1)?.push(col);
    else if (runs.at(-1)?.length !== 0) runs.push([]);
  }
  const data = rowsFrom(r.data.first, r.data.last);
  /** What a column holds. */
  const kindsOf = (col: number | undefined): Set<string> =>
    new Set(col === undefined ? [] : data.flatMap((row) => { const c = s.cells.get(row, col); return c === undefined || !isFilled(c) ? [] : [typingKind(c, model.styles)]; }));
  const isFigures = (col: number | undefined): boolean => { const kinds = kindsOf(col); return kinds.size === 1 && kinds.has("number"); };
  const endOf = (cols: readonly number[]): number => data.findLast((row) => cols.some((col) => isFilled(s.cells.get(row, col)))) ?? 0;
  /** Whether a run may be more figures of the rows of `first`: it begins with no name and no day, nor do both begin with figures. */
  const isMore = (run: readonly number[], first: readonly number[]): boolean => {
    const kinds = kindsOf(run[0]);
    return !kinds.has("text") && !kinds.has("date") && !(isFigures(run[0]) && isFigures(first[0])) && endOf(run) === endOf(first);
  };
  const tables: number[][] = [];
  const held = runs.filter((run) => run.length > 0);
  while (held.length > 0) {
    const first = held.shift() ?? [];
    const next = held.findIndex((run) => !isMore(run, first));
    const more = next < 0 ? held.length : next;
    const isSpaced = more > 1 || (more === 1 && !first.some(isFigures));
    tables.push([...first, ...held.splice(0, isSpaced ? more : 0).flat()]);
  }
  const ties = tables.length < 2 ? [] : tiesOn(s, model);
  /** Whether something takes both in at least two of the rows, or in the only one. */
  const isTied = (a: readonly number[], b: readonly number[]): boolean =>
    ties.some((tie) => [a, b].every((cols) => tie.some((x) => cols.some((col) => x.left <= col && col <= x.right) && Math.min(x.bottom, r.data.last) - Math.max(x.top, r.data.first) >= Math.min(1, r.data.last - r.data.first))));
  for (let j = 1; j < tables.length; j++) {
    const own = tables[j] ?? [];
    const i = tables.findIndex((cols, k) => k < j && (readsRows(s, r, own, cols) || readsRows(s, r, cols, own) || isTied(own, cols)));
    if (i < 0) continue;
    tables.splice(i, j - i + 1, tables.slice(i, j + 1).flat());
    j = i;
  }
  return tables;
}

/** Functions that make one figure of the rows over them. */
const OVER_ALL = /^=(?:SUM|SUBTOTAL|AGGREGATE|AVERAGE|COUNT|COUNTA|MAX|MIN|MEDIAN|PRODUCT)\(/iu;

/** Whether a row of a list from row `first` to `end` is its total by what it holds, where no word says so: each cell a figure of the rows over it, and a column with none, where the list has several. */
export function sumsUp(sheet: SheetModel, row: number, first: number, end: number, cols: readonly number[]): boolean {
  const held = cols.flatMap((col) => sheet.cells.get(row, col) ?? []).filter(isFilled);
  return (
    row - first > 1 &&
    held.length > 0 &&
    (held.length < cols.length || cols.length === 1) &&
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
