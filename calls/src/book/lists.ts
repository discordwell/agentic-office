// The lists of a sheet: its Excel tables, and rows under headings that are no table.
import { isCounted, isFilled, regionsOf, shownText, TOTAL_LABEL } from "@agentic-office/service/core/regions";
import type { Region, SheetModel, TableModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { tablesIn } from "@agentic-office/service/ao/xlsx";
import { columnLetters, type Area } from "@agentic-office/types";
import { cellsSaid, meets } from "./address.ts";
import type { BookList } from "./types.ts";

/** A list with its rows by number: `first` to `last` are its own, between its headings and its total. */
export interface List extends BookList {
  readonly at: SheetModel;
  readonly left: number;
  readonly right: number;
  readonly first: number;
  readonly last: number;
}

function listOf(model: WorkbookModel, at: SheetModel, rows: { header: number | null; first: number; last: number; total: number | null }, cols: { left: number; right: number }, table: TableModel | null): List {
  const { header, first, last, total } = rows;
  const headings = Array.from({ length: cols.right - cols.left + 1 }, (_, k) => {
    const col = cols.left + k;
    const head = header === null ? undefined : at.cells.get(header, col);
    return { column: columnLetters(col), text: head === undefined ? "" : shownText(head, model).shown, formula: formulaDown(at, col, first, last) };
  });
  const cells = cellsSaid({ top: header ?? first, bottom: Math.max(last, header ?? first), ...cols });
  return { sheet: at.name, cells, table: table?.name ?? null, headings, header, total, at, ...cols, first, last };
}

/** The formula of a column's first row, where every row has it. */
function formulaDown(sheet: SheetModel, col: number, first: number, last: number): string | null {
  const c = sheet.cells.get(first, col);
  if (c?.input.kind !== "formula" || c.formula === null) return null;
  for (let row = first + 1; row <= last; row++)
    if (sheet.cells.get(row, col)?.formula?.relative !== c.formula.relative) return null;
  return c.input.text;
}

function ofTable(model: WorkbookModel, sheet: SheetModel, t: TableModel): List {
  const { top, bottom, left, right } = t.range;
  const first = top + (t.header ? 1 : 0);
  return listOf(model, sheet, { header: t.header ? top : null, first, last: bottom - (t.totals ? 1 : 0), total: t.totals ? bottom : null }, { left, right }, t);
}

/** The lists of a region that is no table: one for each that stands beside another in its rows. */
function ofRegion(model: WorkbookModel, sheet: SheetModel, r: Region): List[] {
  const { headerRow: header, totalRow: total, data } = r;
  if (header === null) return [];
  const tables = tablesIn(sheet, { ...r.range, data });
  return tables.flatMap((cols) => {
    const [left, right] = [cols[0], cols.at(-1)];
    if (left === undefined || right === undefined) return [];
    if (tables.length < 2) return [listOf(model, sheet, { header, first: data.first, last: data.last, total }, { left, right }, null)];
    // One of several side by side ends where its own columns do, and has a total of its own or none.
    const filled = (row: number): boolean => cols.some((col) => isFilled(sheet.cells.get(row, col)));
    let last = data.first;
    while (filled(last + 1)) last++;
    const own = cols.map((col) => sheet.cells.get(last, col)).find(isFilled);
    const totalled = last > data.first && own !== undefined && TOTAL_LABEL.test(shownText(own, model).shown);
    return [listOf(model, sheet, { header, first: data.first, last: totalled ? last - 1 : last, total: totalled ? last : null }, { left, right }, null)];
  });
}

/** A sheet's lists, from the top. */
export function listsOf(model: WorkbookModel, sheet: SheetModel): List[] {
  const tables = sheet.tables.map((t) => ofTable(model, sheet, t));
  const taken: readonly Area[] = sheet.tables.map((t) => t.range);
  // A list of one row or two is one all the same; a longer one whose columns hold a mix of kinds may be a form.
  // What a pivot table shows is no list of somebody's; what it counts is one, whatever its columns hold.
  const drawn = (r: Region): boolean => sheet.cells.row(r.headerRow ?? r.data.first).some((c) => c.role === "pivot_cell" && c.at.col >= r.range.left && c.at.col <= r.range.right);
  const isList = (r: Region): boolean => r.source !== "form" && !drawn(r) && (r.confidence === "high" || r.data.last - r.data.first < 2 || isCounted(model, r));
  const others = regionsOf(sheet, model)
    .filter((r) => isList(r) && !taken.some((t) => meets(t, r.range)))
    .flatMap((r) => ofRegion(model, sheet, r));
  return [...tables, ...others].toSorted((a, b) => a.first - b.first || a.left - b.left);
}

export const listSaid = ({ sheet, cells, table, headings, header, total }: List): BookList => ({ sheet, cells, table, headings, header, total });
