// The lists of a sheet: its Excel tables, and rows under headings that are no table.
import { isCounted, isFilled, regionsOf, shownText, TOTAL_LABEL } from "@agentic-office/service/core/regions";
import { formsDown, type Region, type SheetModel, type TableModel, type WorkbookModel } from "@agentic-office/service/core/sml";
import { tablesIn } from "@agentic-office/service/ao/xlsx";
import { columnLetters, type Area } from "@agentic-office/types";
import { addressOf, cellsSaid, meets, type Place } from "./address.ts";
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
  const { relative } = c.formula;
  let alike = 0;
  formsDown(sheet.cells, col, first, last, (f) => {
    if ((f.form?.relative ?? f.cell().formula?.relative) === relative) alike++;
  });
  // A table with headings alone has no row yet, and its formula stands where the first will.
  return alike === Math.max(0, last - first + 1) ? c.input.text : null;
}

function ofTable(model: WorkbookModel, sheet: SheetModel, t: TableModel): List {
  const { top, bottom, left, right } = t.range;
  const first = top + (t.header ? 1 : 0);
  return listOf(model, sheet, { header: t.header ? top : null, first, last: bottom - (t.totals ? 1 : 0), total: t.totals ? bottom : null }, { left, right }, t);
}

/** Functions that make one figure of the rows over them. */
const OVER_ALL = /^=(?:SUM|SUBTOTAL|AGGREGATE|AVERAGE|COUNT|COUNTA|MAX|MIN|MEDIAN|PRODUCT)\(/iu;

/** Whether a list's last row is its total by what it holds, where no word says so: each cell a figure of the rows over it. */
function sumsUp(sheet: SheetModel, row: number, first: number, cols: readonly number[]): boolean {
  const held = cols.flatMap((col) => sheet.cells.get(row, col) ?? []).filter(isFilled);
  return (
    row - first > 1 &&
    held.length > 0 &&
    held.length < cols.length &&
    held.every((c) => c.input.kind === "formula" && OVER_ALL.test(c.input.text) && c.formula?.refs.some((r) => r.kind === "range" && r.sheet === null && r.range.left === c.at.col && r.range.right === c.at.col && r.range.top <= first && r.range.bottom === row - 1) === true)
  );
}

/** The lists of a region that is no table: one for each that stands beside another in its rows. */
function ofRegion(model: WorkbookModel, sheet: SheetModel, r: Region): List[] {
  const { headerRow: header, totalRow: total, data } = r;
  if (header === null) return [];
  const tables = tablesIn(sheet, { ...r.range, data });
  return tables.flatMap((cols) => {
    const [left, right] = [cols[0], cols.at(-1)];
    if (left === undefined || right === undefined) return [];
    const sums = (row: number): boolean => sumsUp(sheet, row, data.first, cols);
    if (tables.length < 2) {
      const rows = total === null && sums(data.last) ? { last: data.last - 1, total: data.last } : { last: data.last, total };
      return [listOf(model, sheet, { header, first: data.first, ...rows }, { left, right }, null)];
    }
    // One of several side by side ends where its own columns do, and has a total of its own or none.
    const filled = (row: number): boolean => cols.some((col) => isFilled(sheet.cells.get(row, col)));
    let last = data.first;
    while (filled(last + 1)) last++;
    const own = cols.map((col) => sheet.cells.get(last, col)).find(isFilled);
    const totalled = last > data.first && ((own !== undefined && TOTAL_LABEL.test(shownText(own, model).shown)) || sums(last));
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

/** The one list at a place, of all that the workbook has; or why it is none. `name`: the place as it was given. */
export function listChosen(all: readonly List[], name: string, { sheet, area }: Pick<Place, "sheet" | "area">): List | { readonly code: string; readonly said: string } {
  const on = all.filter((l) => l.at === sheet);
  const found = area === null ? on : on.filter((l) => area.top <= (l.total ?? l.last) && (l.header ?? l.first) <= area.bottom && area.left <= l.right && l.left <= area.right);
  const [only, second] = found;
  if (only !== undefined && second === undefined) return only;
  const lists = on.map((l) => addressOf(l.sheet, l.cells)).join(", ");
  return only === undefined
    ? { code: "list_unknown", said: `${name} holds no rows under headings${lists === "" ? "" : `; the lists of ${sheet.name} are ${lists}`}` }
    : { code: "list_unclear", said: `${name} holds ${found.length} lists, ${lists}: name one of them` };
}

export const listSaid = ({ sheet, cells, table, headings, header, total }: List): BookList => ({ sheet, cells, table, headings, header, total });

/**
 * The word each column of a list goes by: its heading, or its letters where that is empty or stands twice. A heading that
 * is another column's letters gives way to its own, so that no two columns go by one word.
 */
export function columnKeys({ headings, left }: List): string[] {
  const texts = headings.map((h) => h.text.trim());
  const keys = texts.map((t, k) => (t === "" || texts.indexOf(t) !== texts.lastIndexOf(t) ? columnLetters(left + k) : t));
  for (;;) {
    const k = keys.findIndex((key, n) => key !== columnLetters(left + n) && keys.indexOf(key) !== keys.lastIndexOf(key));
    if (k < 0) return keys;
    keys[k] = columnLetters(left + k);
  }
}
