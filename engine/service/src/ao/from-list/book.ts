// The workbook made of lists, a sheet each, and every cell of it held against the file again, read from the workbook
// as any program reads one.
import { DEFAULT_LIMITS, openPackage } from "../../core/opc/index.ts";
import { formatKind, readWorkbook, renderNumber } from "../../core/sml/index.ts";
import { columnLetters } from "@agentic-office/types";
import { MAX_COLS, MAX_ROWS, tableBook, type TableCell } from "../../workbook/index.ts";
import { wordsOf, type ListCell } from "./columns.ts";
import type { ListRead } from "./list.ts";

/** The longest text a cell holds in Excel. */
const MOST_LETTERS = 32_767;

export interface NamedList {
  readonly sheet: string;
  readonly read: ListRead;
}

/** The values ao makes a workbook of at once and reads back again, by the memory it has. */
const MOST_VALUES = 3_000_000;
const count = (n: number): string => n.toLocaleString("en-US");

/** Why a sheet cannot hold a list, or null for one it can. */
export function tooBig({ rows, columns }: ListRead): string | null {
  if (rows.length > MAX_ROWS) return `it has ${count(rows.length)} rows, and a sheet holds ${count(MAX_ROWS)}`;
  if (columns.length > MAX_COLS) return `it has ${count(columns.length)} columns, and a sheet holds ${count(MAX_COLS)}`;
  const values = rows.reduce((n, r) => n + r.filter((c) => c !== null).length, 0);
  if (values > MOST_VALUES) return `it has ${count(values)} values, and ao makes a workbook of up to ${count(MOST_VALUES)} at once: give it in parts, each a file of its own`;
  for (const [r, row] of rows.entries())
    for (const [k, c] of row.entries())
      if (typeof c?.value === "string" && c.value.length > MOST_LETTERS)
        return `the value for ${columnLetters(k + 1)}${r + 1} has ${count(c.value.length)} characters, and a cell holds ${count(MOST_LETTERS)}`;
  return null;
}

const tableCell = (c: ListCell | null): TableCell | null =>
  c === null ? null : { value: c.value, format: c.format, shown: c.turned ? c.raw.padEnd(10, "0") : typeof c.value === "string" ? c.value : c.raw };

export const listBook = (lists: readonly NamedList[]): Uint8Array =>
  tableBook(lists.map(({ sheet, read }) => ({ name: sheet, rows: read.rows.map((r) => r.map(tableCell)), header: read.header })));

export interface Held {
  readonly cells: number;
  /** Cells that do not hold what the file writes, a line each. */
  readonly wrong: readonly string[];
  /** Cells whose number is the file's and shows in another form: `B3 "1.5E3" as 1500`. */
  readonly otherwise: readonly string[];
}

const digitsOf = (s: string): string =>
  s
    .replace(/^\s*\((.*)\)\s*$/u, "-$1")
    .replace(/[^\d.,:eE+-]|(?<!\d)[eE]|[eE](?!\d|[+-]\d)/gu, "")
    .replace(/^\+/u, "")
    .replace(/[.,](?=\d{3}(?:\D|$))/gu, "")
    .replace(",", ".")
    .replace(/^(-?)0+(?=\d)/u, "$1")
    .replace(/^(-?)\./u, "$10.");

/** Whether a number shows the digits the file writes, whichever marks part them. */
const showsSame = (shown: string, raw: string): boolean => digitsOf(shown) === digitsOf(raw);

/** Each list's cells against those the workbook holds; null for a workbook that does not open. */
export function heldAgainst(book: Uint8Array, lists: readonly NamedList[]): Held | null {
  const opened = openPackage(book, DEFAULT_LIMITS, ["spreadsheet"]);
  const read = opened.ok ? readWorkbook(opened.doc) : null;
  if (read === null || !read.ok) return null;
  const { model } = read;
  let cells = 0;
  const [wrong, otherwise]: [string[], string[]] = [[], []];
  lists.forEach(({ read: list }, s) => {
    const sheet = model.sheets[s];
    let there = 0;
    list.rows.forEach((row, r) => {
      there += sheet?.cells.row(r + 1).length ?? 0;
      row.forEach((c, k) => {
        const has = sheet?.cells.get(r + 1, k + 1);
        if (c === null) return;
        cells++;
        there--;
        const at = `${columnLetters(k + 1)}${r + 1}`;
        const v = has?.input;
        const same =
          typeof c.value === "string"
            ? v?.kind === "text" && v.s === wordsOf(c.raw).replace(/\r\n?/gu, "\n")
            : typeof c.value === "number"
              ? v?.kind === "number" && v.n === c.value
              : v?.kind === "bool" && String(v.b) === c.raw.trim().toLowerCase();
        if (!same) wrong.push(`${at} "${c.raw}"`);
        else if (v?.kind === "number" && !c.turned) {
          const code = model.styles.xf(has?.xf ?? (0 as never))?.code ?? "General";
          const r2 = renderNumber(v, code, model.date1904);
          const shown = "shown" in r2 ? r2.shown.trim() : "";
          if (!/^(?:date|time)$/u.test(formatKind(code)) && !showsSame(shown, c.raw)) otherwise.push(`${at} "${c.raw.trim()}" as ${shown}`);
        }
      });
    });
    if (there !== 0) wrong.push(`${there} more cells than the file writes`);
  });
  return { cells, wrong, otherwise };
}
