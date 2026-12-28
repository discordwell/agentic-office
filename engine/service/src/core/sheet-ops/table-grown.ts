// A table grown from its own first cell to a larger range, as dragging its corner grows it in Excel: a column more takes
// its name from its header cell, a row more is a row of data, and its filter buttons run on over both. A range over
// another table, a merge or the sheet's own filter is no growth, nor is one past a row of totals or past the last row
// that holds something.
import { formatA1, type RangeAt, type TableIn } from "@agentic-office/types";
import { attrSplice, childNamed, childrenNamed } from "../refs/sheet-xml.ts";
import type { SheetModel, TableModel } from "../sml/index.ts";
import { elementRange, escapeAttribute, tagName, type XmlSplice, type XmlTokens } from "../xml/index.ts";

const meets = (a: RangeAt, b: RangeAt): boolean =>
  a.top <= b.bottom && b.top <= a.bottom && a.left <= b.right && b.left <= a.right;

const holds = (sheet: SheetModel, row: number, r: RangeAt): boolean =>
  Array.from({ length: r.right - r.left + 1 }, (_, k) => sheet.cells.get(row, r.left + k)).some(
    (c) => c !== undefined && (c.cached !== null || c.formula !== null),
  );

/** Whether `r` runs on past the table to a last row that holds nothing, which is no row of it yet. */
export const pastContent = (sheet: SheetModel, t: TableModel, r: RangeAt): boolean =>
  r.bottom > t.range.bottom && !holds(sheet, r.bottom, r);

/** The table of the sheet that `r` holds from the table's own first cell on and is larger than; null for none. */
export function tableUnder(sheet: SheetModel, r: RangeAt, asked: TableIn): TableModel | null {
  const t = sheet.tables.find((x) => x.range.top === r.top && x.range.left === r.left);
  if (t === undefined || t.range.right > r.right || t.range.bottom > r.bottom) return null;
  const same = t.range.right === r.right && t.range.bottom === r.bottom;
  const named = asked.name === null || asked.name.toLowerCase() === t.name.toLowerCase();
  return same || !named || (asked.style !== null && asked.style !== t.style) ? null : t;
}

/** Why the table cannot grow to `r`; null when it can. */
export function notGrown(sheet: SheetModel, t: TableModel, r: RangeAt): string | null {
  const on = (a: RangeAt): string => formatA1(a, null);
  const other = sheet.tables.find((x) => x !== t && meets(x.range, r));
  const merge = sheet.merges.find((m) => meets(m, r));
  if (!t.header) return "it has no header row to name a column by";
  if (t.query !== null) return "a query fills it, which sets its range";
  if (t.totals && r.bottom > t.range.bottom)
    return `its last row, ${t.range.bottom}, is its totals: put a row in above it with a \`+ |\` line`;
  if (other !== undefined) return `the table ${other.name} is on ${on(other.range)}`;
  if (merge !== undefined) return `the merged cells ${on(merge)} are in the way`;
  if (sheet.autoFilter !== null && meets(sheet.autoFilter, r))
    return `the sheet's own filter is on ${on(sheet.autoFilter)}`;
  return null;
}

/** The table part's splices for `r`, whose header cells read `columns`, left to right. */
/** The table asked for by its name on fewer of its own rows, its headings among them: null where it is none. */
export const shrunkTo = (sheet: SheetModel, r: RangeAt, name: string | null | undefined): TableModel | null =>
  sheet.tables.find((t) => t.name.toLowerCase() === name?.toLowerCase() && !t.totals && r.top === t.range.top && r.left === t.range.left && r.right === t.range.right && r.bottom < t.range.bottom && r.bottom > r.top) ?? null;

export function grownSplices(t: XmlTokens, table: TableModel, r: RangeAt, columns: readonly string[]): XmlSplice[] {
  const filter = childNamed(t, t.root, "autoFilter");
  const list = childNamed(t, t.root, "tableColumns");
  const last = list === undefined ? undefined : childrenNamed(t, list, "tableColumn").at(-1);
  if (list === undefined || last === undefined) throw new RangeError(`the table ${table.name} lists no columns`);
  const fresh = columns.slice(table.columns.length);
  const top = Math.max(0, ...table.columns.map((c) => c.id));
  const at = elementRange(t, last).to;
  const text = fresh
    .map((n, k) => `<${tagName(t, last)} id="${top + k + 1}" name="${escapeAttribute(n, '"')}"/>`)
    .join("");
  const data = { ...r, bottom: table.totals ? r.bottom - 1 : r.bottom };
  return [
    attrSplice(t, t.root, "ref", formatA1(r, null)),
    ...(filter === undefined ? [] : [attrSplice(t, filter, "ref", formatA1(data, null))]),
    ...(fresh.length === 0
      ? []
      : [attrSplice(t, list, "count", String(columns.length)), { from: at, to: at, text }]),
  ];
}
