// Small workbooks for the tests of the calls: each sheet's rows as values, a formula with what it came to.
import { bookBytes, type BookSpec, type SheetSpec } from "../../../engine/service/src/core/sml/fixtures/book.fixture.ts";
import { columnLetters } from "@agentic-office/types";

export type Cell = number | string | boolean | null | { readonly f: string; readonly v?: number | string };
export type Rows = readonly (readonly Cell[])[];

const esc = (s: string): string => s.replace(/&/gu, "&amp;").replace(/</gu, "&lt;");

function cellXml(ref: string, c: Cell): string {
  if (c === null) return "";
  if (typeof c === "number") return `<c r="${ref}"><v>${c}</v></c>`;
  if (typeof c === "boolean") return `<c r="${ref}" t="b"><v>${Number(c)}</v></c>`;
  if (typeof c === "string") return `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${esc(c)}</t></is></c>`;
  const v = c.v === undefined ? "" : `<v>${esc(String(c.v))}</v>`;
  return `<c r="${ref}"${typeof c.v === "string" ? ' t="str"' : ""}><f>${esc(c.f)}</f>${v}</c>`;
}

const dataOf = (rows: Rows): string =>
  `<sheetData>${rows.map((r, k) => `<row r="${k + 1}">${r.map((c, i) => cellXml(`${columnLetters(i + 1)}${k + 1}`, c)).join("")}</row>`).join("")}</sheetData>`;

export const sheet = (name: string, rows: Rows, more: Partial<SheetSpec> = {}): SheetSpec => ({ name, body: dataOf(rows), ...more });
export const book = (sheets: Readonly<Record<string, Rows>>, more: Partial<BookSpec> = {}): Uint8Array =>
  bookBytes({ sheets: Object.entries(sheets).map(([name, rows]) => sheet(name, rows)), ...more });

/** A hire list: its headings, a row for each boat with what its hours come to, and their sum. */
export function hires(rows: readonly (readonly [boat: string, hours: number, fee: number])[]): Cell[][] {
  const sum = rows.reduce((n, [, hours, fee]) => n + hours * fee, 0);
  return [
    ["Boat", "Hours", "Fee", "Total"],
    ...rows.map(([boat, hours, fee], k): Cell[] => [boat, hours, fee, { f: `B${k + 2}*C${k + 2}`, v: hours * fee }]),
    ["All", null, null, { f: `SUM(D2:D${rows.length + 1})`, v: sum }],
  ];
}
