// Which table's heading a sheet repeats atop its pages, and the tables under it whose rows print there under a heading
// that is not theirs: tables stand one under the other, and only one can have its heading repeated. A table that
// crosses no page needs none; one that fits a page starts on a page of its own where the print area gives its range
// apart from the rows above it.
import { formatA1 } from "@agentic-office/types";
import { isHeading } from "../regions/grid.ts";
import { apart, gridOf } from "../regions/grid-rows.ts";
import { typingKind } from "../regions/typing.ts";
import { regionsOf } from "../regions/index.ts";
import { shownText } from "../regions/shown.ts";
import type { PrintFacts, Region, SheetModel, WorkbookModel } from "../sml/index.ts";
import type { Band } from "./empty.ts";
import { printEstimate, type PrintEstimate } from "./estimate.ts";
import { printArea } from "./extent.ts";
import { holds } from "./measure.ts";

/** A table with a heading: its header row to its last. */
interface Table extends Band {
  readonly left: number;
  readonly right: number;
}

/**
 * Whether a row read as a heading goes on a list: over it, with none between that looks otherwise or fills other
 * columns, stands a row with a number, as in a list of names and values of which one value is in words.
 */
function goesOn(model: WorkbookModel, sheet: SheetModel, row: number): boolean {
  const grid = gridOf(sheet, model.styles);
  const line = (r: number): string => grid.filled(r).map((c) => `${c.at.col} ${apart(grid.styles, c)}`).join(" | ");
  for (let r = row - 1; r > 0 && line(r) === line(row); r--)
    if (grid.filled(r).some((c) => typingKind(c, grid.styles) === "number" && !isHeading(c, grid.styles))) return true;
  return false;
}

/** The sheet's regions, each with its heading's row but where that goes on a list. */
const headedOf = (model: WorkbookModel, sheet: SheetModel): Region[] =>
  regionsOf(sheet, model).map((r) => (r.headerRow !== null && goesOn(model, sheet, r.headerRow) ? { ...r, headerRow: null } : r));

const tablesOf = (model: WorkbookModel, sheet: SheetModel): Table[] =>
  headedOf(model, sheet)
    .flatMap(({ headerRow, range }: Region) =>
      headerRow === null ? [] : [{ first: headerRow, last: range.bottom, left: range.left, right: range.right }],
    )
    .toSorted((a, b) => a.first - b.first);

/** The pages down, by number, that start among a table's rows, past its header row. */
const crossedIn = (t: Band, down: PrintEstimate["rowsDown"]): number[] =>
  down.flatMap((p, k) => (k > 0 && p.first > t.first && p.first <= t.last ? [k + 1] : []));

/** The pages of a sheet as the estimate says them, then as other programs lay them, that a table crosses first. */
const layings = (e: PrintEstimate): PrintEstimate["rowsDown"][] => [e.rowsDown, ...e.laidDown, e.wholeDown];
const crosses = (t: Band, e: PrintEstimate): boolean => layings(e).some((down) => crossedIn(t, down).length > 0);

/** Whether a row that repeats says what a table's own header does, over its every column. */
function saysOwn(model: WorkbookModel, sheet: SheetModel, titles: Band, t: Table): boolean {
  const said = (row: number, col: number): string => {
    const c = sheet.cells.get(row, col);
    return c === undefined ? "" : shownText(c, model).shown.trim().toLowerCase();
  };
  const cols = Array.from({ length: t.right - t.left + 1 }, (_, k) => t.left + k);
  for (let row = titles.first; row <= titles.last; row++)
    if (cols.every((c) => said(row, c) === said(t.first, c))) return true;
  return false;
}

/** The header the sheet freezes, or all the rows it freezes where none reads as one; else its first. */
export function headerRows(model: WorkbookModel, sheet: SheetModel): PrintFacts["titleRows"] {
  const heads = headedOf(model, sheet).flatMap((r) => (r.headerRow === null ? [] : [r.headerRow]));
  const frozen = sheet.frozen?.rows ?? 0;
  const row = frozen === 0 ? heads[0] : heads.find((h) => h <= frozen);
  if (row !== undefined) return { first: row, last: row };
  return frozen === 0 ? null : { first: 1, last: frozen };
}

/**
 * The rows a sheet's set-up is to repeat atop its pages: its header (headerRows), where its table runs past a page.
 * Where another table alone does, that one's; where the later pages hold only whole tables with headings of their own,
 * none. null for a sheet on one page.
 */
export function repeatedRows(model: WorkbookModel, sheet: SheetModel): PrintFacts["titleRows"] {
  const e = printEstimate(model, sheet);
  if (e.down < 2) return null;
  const rows = headerRows(model, sheet);
  const tables = tablesOf(model, sheet);
  const own = tables.find((t) => rows !== null && t.first >= rows.first && t.first <= rows.last);
  if (rows === null || own === undefined || crosses(own, e)) return rows;
  const others = tables.filter((t) => t.first > rows.last && !saysOwn(model, sheet, rows, t));
  const next = others.find((t) => crosses(t, e));
  if (next !== undefined) return { first: next.first, last: next.first };
  const headless = regionsOf(sheet, model).some((r) => r.headerRow === null && r.range.top > own.last);
  const whole = layings(e).every((down) => down.slice(1).every((p) => others.some((t) => t.first >= p.first && t.first <= p.last)));
  return whole && !headless ? null : rows;
}

/** A table whose rows print on later pages under the heading of another, which the sheet repeats. */
export interface Misheaded {
  readonly table: Table;
  /** The first of its rows there, and the pages down that show them, by number. */
  readonly from: number;
  readonly pages: readonly number[];
  /** Whether the pages as the estimate says them do so; else only a program that puts fewer rows on a page. */
  readonly sure: boolean;
}

export function misheaded(model: WorkbookModel, sheet: SheetModel): Misheaded[] {
  const titles = sheet.print.titleRows;
  if (titles === null) return [];
  const e = printEstimate(model, sheet);
  const heads = (t: Table): boolean => {
    for (let row = titles.first; row <= titles.last; row++)
      if (sheet.cells.row(row).some((c) => c.at.col >= t.left && c.at.col <= t.right && holds(c))) return true;
    return false;
  };
  return tablesOf(model, sheet).flatMap((table) => {
    const down = layings(e).find((d) => crossedIn(table, d).length > 0) ?? [];
    const pages = crossedIn(table, down);
    const from = down[(pages[0] ?? 0) - 1]?.first;
    if (table.first <= titles.last || from === undefined) return [];
    if (!heads(table) || saysOwn(model, sheet, titles, table)) return [];
    return [{ table, from, pages, sure: down === e.rowsDown }];
  });
}

/** Where a table starts with what is written right above its header, a title or a note, down to row `after`. */
function topOf(sheet: SheetModel, t: Table, after: number): number {
  let top = t.first;
  while (top - 1 > after && sheet.cells.row(top - 1).some(holds)) top--;
  return top;
}

/** The sheet printing its range apart from each row of `starts` on, so that each of them starts a page; null where it cannot. */
function parted(model: WorkbookModel, sheet: SheetModel, starts: readonly number[]): SheetModel | null {
  const area = sheet.print.page.area === null ? null : printArea(sheet);
  if (sheet.print.page.area !== null && area?.parts.length !== 1) return null;
  const e = printEstimate(model, sheet);
  const [left, right, top] = [e.across[0]?.first ?? 1, e.across.at(-1)?.last ?? 1, e.rowsDown[0]?.first ?? 1];
  const solid = [...sheet.merges, ...sheet.charts.flatMap((c) => (c.at === null ? [] : [c.at]))];
  if (starts.some((s) => solid.some((a) => a.top < s && a.bottom >= s))) return null;
  const lastIn = (first: number, last: number): number => {
    let row = last;
    while (row > first && !sheet.cells.row(row).some(holds) && !solid.some((a) => a.top <= row && a.bottom >= row)) row--;
    return row;
  };
  const from = [top, ...starts];
  const ranges = from.map((first, k) => {
    const last = from[k + 1] === undefined ? e.bottom : lastIn(first, (from[k + 1] ?? first) - 1);
    return formatA1({ top: first, bottom: last, left, right }, null);
  });
  return { ...sheet, print: { ...sheet.print, page: { ...sheet.print.page, area: ranges.join(", ") } } };
}

/** How a sheet is to print each table of `misheaded` under its own heading. */
export type Mend =
  /** Each on pages of its own by the print area; `kept`: the repeated heading stays, as its own table needs it. */
  | { readonly kind: "apart"; readonly sheet: SheetModel; readonly kept: boolean }
  /** The one table's own heading repeated in place of the other's, whose table needs none. */
  | { readonly kind: "own"; readonly sheet: SheetModel }
  /** No set-up does: a sheet of its own. */
  | { readonly kind: "none" };

export function headingMend(model: WorkbookModel, sheet: SheetModel, found: readonly Misheaded[]): Mend {
  const titles = sheet.print.titleRows;
  const tables = tablesOf(model, sheet);
  const owns = (t: Table): boolean => titles !== null && t.first >= titles.first && t.first <= titles.last;
  const now = printEstimate(model, sheet);
  const kept = tables.some((t) => owns(t) && crosses(t, now));
  const base = kept ? sheet : { ...sheet, print: { ...sheet.print, titleRows: null } };
  const starts = new Set<number>();
  let cross: readonly Table[] = found.map((m) => m.table);
  while (cross.length > 0) {
    const before = starts.size;
    for (const t of cross) {
      const above = tables.filter((x) => x.last < t.first).at(-1);
      starts.add(topOf(sheet, t, above?.last ?? 0));
    }
    const to = starts.size === before ? null : parted(model, base, [...starts].toSorted((a, b) => a - b));
    if (to === null) break;
    const then = printEstimate(model, to);
    cross = tables.filter((t) => !(kept && owns(t)) && crosses(t, then));
    if (cross.length === 0) return { kind: "apart", sheet: to, kept };
  }
  const [one, more] = found;
  if (!kept && one !== undefined && more === undefined) {
    const { first } = one.table;
    const to = { ...sheet, print: { ...sheet.print, titleRows: { first, last: first } } };
    if (misheaded(model, to).length === 0) return { kind: "own", sheet: to };
  }
  return { kind: "none" };
}
