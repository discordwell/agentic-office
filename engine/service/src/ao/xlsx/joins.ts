// Rows a save typed with their numbers right under a list's last row, `10 | Yard | 2 | 15` under a table of A1:C9: rows of
// the list, as a `+ |` line's are. The save writes their cells, and then each table, name, total, rule and chart that
// ends with the list takes them (core/refs/join.ts), and a formula column goes on into the cells they leave empty. A row
// that plainly is none of the list's (joins-why.ts) stays outside, and the receipt says what leaves it out, where a table
// or a name ends right above it: nothing on the sheet shows that.
import { isCounted, isFilled, listsIn, regionsOf } from "../../core/regions/index.ts";
import type { Region, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { translateFormula } from "../../core/formula/index.ts";
import type { Area, CellAt } from "@agentic-office/types";
import { mapped, origin } from "./changed.ts";
import { linesMoved } from "./lines-moved.ts";
import type { SheetEdit } from "./edits.ts";
import { grownFormulas, readsOn, spansOf, type Read, type Spans } from "./joins-spans.ts";
import { filledSaid, GAP, keptSaid, outsideSaid, TOTALS, UNDER_TOTAL, whyNone } from "./joins-why.ts";
import { writtenCells } from "./written-cells.ts";

/** A list of a sheet the save writes, where the save leaves it. */
export interface List {
  /** Its data rows over the columns the new rows are written in. */
  readonly area: Area;
  readonly header: number | null;
  /** Its total's row, where that is right under them. */
  readonly total: number | null;
  /** The table it is, by name. */
  readonly table: string | null;
  /** The rows `+ |` lines put right under its last one, which `area` counts among its own. */
  readonly put: number;
}

/** Rows to make rows of the list right above them. */
export interface Joining {
  readonly sheet: SheetModel;
  readonly list: Area;
  readonly headed: boolean;
  /** It is an Excel table. */
  readonly isTable: boolean;
  readonly count: number;
  /** The save's own formulas over exactly the list's rows, which read as their lines say. */
  readonly keep: readonly CellAt[];
  /** The formula columns' formulas for the cells the rows leave empty, each for its area's first cell. */
  readonly fills: readonly { readonly area: Area; readonly formula: string }[];
  /** What the receipt says where the core will not join them. */
  readonly outside: readonly string[];
  /** What it says once they are joined, beside what grew: the cells filled, and the names that did not grow. */
  readonly inside: readonly string[];
}

type Moves = ReturnType<typeof linesMoved>;

/** The first or the last row of a list the save keeps, where it leaves it; null for none. */
function edge(from: number, to: number, moves: Moves): number | null {
  const step = from <= to ? 1 : -1;
  for (let row = from; row !== to + step; row += step) {
    const now = mapped(row, "rows", moves);
    if (now !== null) return now;
  }
  return null;
}

/** The columns of a region in runs, parted by a column with neither a header nor a filled cell: tables side by side. */
function columnRuns(r: Region): [number, number][] {
  const held = new Set(r.columns.filter((c) => c.filled > 0 || c.header !== null).map((c) => c.col));
  const runs: [number, number][] = [];
  for (let col = r.range.left; col <= r.range.right; col++) {
    if (!held.has(col)) continue;
    const last = runs.at(-1);
    if (last !== undefined && last[1] === col - 1) last[1] = col;
    else runs.push([col, col]);
  }
  return runs;
}

/** The last row of the list in these columns of a region: one that ends above another beside it, filled to its own end. */
function ownEnd(was: SheetModel, r: Region, [a, z]: readonly [number, number], asked: boolean): number {
  const filled = (row: number): boolean => was.cells.row(row).some((c) => c.at.col >= a && c.at.col <= z && isFilled(c));
  let end = r.data.last;
  while (end > r.data.first && !filled(end)) end--;
  for (let row = r.data.first; row < end && !asked; row++) if (!filled(row)) return r.data.last;
  return end;
}

/** The rows a save writes cells of, each with its columns, where it leaves them: every one, and those that held nothing. */
interface Rows {
  readonly written: ReadonlyMap<number, readonly number[]>;
  readonly fresh: ReadonlyMap<number, readonly number[]>;
}

function rowsWritten(was: SheetModel, edits: readonly SheetEdit[], moves: Moves): Rows {
  const from = new Map<number, number | null>();
  const [written, fresh] = [new Map<number, number[]>(), new Map<number, number[]>()];
  const put = (to: Map<number, number[]>, row: number, col: number): void => {
    const had = to.get(row);
    if (had === undefined) to.set(row, [col]);
    else had.push(col);
  };
  for (const { row, col } of writtenCells(edits)) {
    if (!from.has(row)) from.set(row, moves.length === 0 ? row : origin(row, "rows", moves));
    const [r, c] = [from.get(row) ?? null, moves.length === 0 ? col : origin(col, "cols", moves)];
    if (c === null) continue;
    put(written, row, col);
    if (r === null || !isFilled(was.cells.get(r, c))) put(fresh, row, col);
  }
  return { written, fresh };
}

/** The sheet's lists of the version the save began from, in the columns of the new rows near each one's end. */
function listsOf(was: SheetModel, before: WorkbookModel, { written }: Rows, moves: Moves, asked: boolean): List[] {
  const inserted = (row: number): boolean => moves.length > 0 && origin(row, "rows", moves) === null;
  return regionsOf(was, before).flatMap((r): List[] => {
    const table = r.source === "excel_table";
    const beside = listsIn(was, before, r);
    if (r.source === "form" || (r.confidence === "low" && !table && !asked && !isCounted(before, r))) return [];
    const lists = beside.length > 0 ? beside.map((l) => ({ a: l.left, z: l.right, end: l.end, sum: l.totalled ? l.last : null })) : columnRuns(r).map(([a, z]) => ({ a, z, end: table ? r.data.last : ownEnd(was, r, [a, z], asked), sum: r.totalRow }));
    return lists.flatMap(({ a, z, end, sum }): List[] => {
      const [first, last] = [edge(r.data.first, end, moves), edge(end, r.data.first, moves)];
      if (first === null || last === null) return [];
      let bottom = last;
      while (inserted(bottom + 1)) bottom++;
      const near = [...written].filter(([row]) => row > bottom && row <= bottom + NEAR).flatMap(([, cols]) => cols);
      const [left, right] = [mapped(a, "cols", moves), mapped(z, "cols", moves)];
      if (left === null || right === null || !near.some((c) => c >= left && c <= right)) return [];
      const at = (row: number | null): number | null => (row === null ? null : mapped(row, "rows", moves));
      return [
        {
          area: { top: first, bottom, left, right },
          header: at(r.headerRow),
          total: at(sum) === bottom + 1 ? bottom + 1 : null,
          table: table ? String(r.id) : null,
          put: bottom - last,
        },
      ];
    });
  });
}

/** Rows under a list's last one that are looked at: the first new ones may stand past a few empty rows. */
const NEAR = 6;

/** Each formula column's formula for the cells the rows leave empty: the one its last two rows hold. */
function fillsOf(s: SheetModel, list: Area, count: number): Joining["fills"] {
  const form = (row: number, col: number): string | null => {
    const c = s.cells.get(row, col);
    const f = c?.formula;
    if (f == null || c?.role !== "own" || f.storage === "array" || f.storage === "dynamic_array") return null;
    return f.storage === "data_table" ? null : f.relative;
  };
  const out: { area: Area; formula: string }[] = [];
  for (let col = list.left; col <= list.right; col++) {
    const own = form(list.bottom, col);
    if (own === null || (list.bottom > list.top && form(list.bottom - 1, col) !== own)) continue;
    const text = s.cells.get(list.bottom, col)?.formula?.stored ?? "";
    for (let row = list.bottom + 1; row <= list.bottom + count; row++) {
      if (isFilled(s.cells.get(row, col))) continue;
      const moved = translateFormula(text, { row: list.bottom, col }, { row, col });
      if (moved === null || moved.offGrid !== 0) continue;
      const last = out.at(-1);
      if (last?.area.left === col && last.area.bottom === row - 1) last.area = { ...last.area, bottom: row };
      else out.push({ area: { top: row, bottom: row, left: col, right: col }, formula: moved.text });
    }
  }
  return out;
}

export interface Joins {
  readonly joins: readonly Joining[];
  readonly said: readonly string[];
}

/** What the save's typed rows do for one list. */
function joinsOf(s: SheetModel, list: List, spans: Spans, rows: Rows, keep: readonly CellAt[]): Joins {
  const { area, header } = list;
  // A row typed over the list's total, which then stands further down, is a new one as well.
  const over =
    list.table === null &&
    list.total !== null &&
    rows.written.has(list.total) &&
    whyNone(s, list, list.total, spans) === null;
  const total = over ? null : list.total;
  const isNew = (row: number): boolean =>
    (over && row === list.total) || rows.fresh.get(row)?.some((c) => c >= area.left && c <= area.right) === true;
  const start = (total ?? area.bottom) + 1;
  let end = start;
  while (isNew(end)) end++;
  if (total !== null || end === start) {
    let row = start;
    while (row <= start + NEAR && !isNew(row)) row++;
    if (!isNew(row) || whyNone(s, list, row, spans) !== null) return { joins: [], said: [] };
    return { joins: [], said: outsideSaid(s, list, spans, row, total === null ? GAP : UNDER_TOTAL) };
  }
  let count = 0;
  let why: string | null = null;
  while (start + count < end && why === null) {
    why = whyNone(s, list, start + count, spans);
    if (why === null) count++;
  }
  const headed = header !== null && header === area.top - 1;
  const grown = { ...list, area: { ...area, bottom: area.bottom + count } };
  // A total right under the rows that join is in its place.
  const outside = why === null || (why === TOTALS && count > 0) ? [] : outsideSaid(s, grown, spans, start + count, why);
  if (count === 0 || !spans.any) return { joins: [], said: outside };
  const fills = fillsOf(s, area, count);
  const join = {
    sheet: s,
    list: area,
    headed,
    isTable: list.table !== null,
    count,
    keep,
    fills,
    outside: outsideSaid(s, list, spans, start, "the workbook could not be grown to take it"),
    inside: [...filledSaid(s, fills), ...keptSaid(s, spans, start, count)],
  };
  return { joins: [join], said: outside };
}

/** The list with the rows `+ |` lines put under it, as an insert grows what ends there; without them where it grew nothing. */
function ended(model: WorkbookModel, s: SheetModel, list: List, reads: readonly Read[], asked: boolean): [List, Spans] {
  const spans = spansOf(model, s, list, reads, asked);
  if (spans.any || list.put === 0) return [list, spans];
  const typed = { ...list, area: { ...list.area, bottom: list.area.bottom - list.put }, put: 0 };
  return [typed, spansOf(model, s, typed, reads, asked)];
}

/**
 * The rows the save typed under a list's last row that are to join it, and what the receipt says of those that stay
 * outside; `after` is the workbook with their cells written, `edits` what was, and `named` a sheet's name in it.
 */
export function rowsJoining(
  before: WorkbookModel,
  after: WorkbookModel,
  edits: readonly SheetEdit[],
  named: (sheet: string) => string,
): Joins {
  const joins: Joining[] = [];
  const said: string[] = [];
  for (const s of after.sheets) {
    const was = before.sheets.find((x) => x.key === s.key);
    const mine = edits.filter((e) => "sheet" in e && named(e.sheet) === s.name);
    if (was === undefined || s.kind !== "worksheet" || !mine.some((e) => e.kind === "set")) continue;
    const moves = linesMoved(mine, mine.find((e) => "sheet" in e)?.sheet ?? "");
    const all = rowsWritten(was, mine, moves);
    // Cells that a formula of several fills are no row of a list: a table has no room for its answer.
    const isLaid = (row: number, col: number): boolean => {
      const c = s.cells.get(row, col);
      return c?.formula?.storage === "dynamic_array" || c?.role === "spill_member";
    };
    const fresh = new Map([...all.fresh].flatMap(([row, cols]) => (cols.some((col) => isLaid(row, col)) ? [] : [[row, cols] as const])));
    const rows = { ...all, fresh };
    if (rows.fresh.size === 0) continue;
    const asked = mine.some((e) => e.kind === "set" && e.ofList === true);
    const lists = listsOf(was, before, rows, moves, asked);
    const reads = lists.length === 0 ? [] : readsOn(after, s);
    for (const [list, spans] of lists.map((l) => ended(after, s, l, reads, asked))) {
      const j = joinsOf(s, list, spans, rows, grownFormulas(after, spans, edits, named));
      joins.push(...j.joins);
      said.push(...j.said);
    }
  }
  return { joins, said };
}
