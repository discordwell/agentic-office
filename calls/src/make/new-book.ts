// make, a workbook of sheets with rows: each value as what it is, its headings bold and held in view, and its columns as
// wide as what stands in them.
import { ERROR_VALUES } from "@agentic-office/contracts";
import { columnLetters } from "@agentic-office/types";
import { authored, DEFAULT_LIMITS, openPackage, savePackage } from "@agentic-office/service/core";
import { renderNumber } from "@agentic-office/service/core/sml";
import { MAX_COLS, MAX_ROWS, serialOfDate, serialOfInstant, sheetNames, tableBook, type TableCell, type TableSheet } from "@agentic-office/service/workbook";
import type { CellValue } from "../book/types.ts";
import type { Note, Refusal, Refused } from "../types.ts";
import { formatUnread } from "./number-format.ts";
import type { BookNew, MadeBase, NewColumn, NewSheet } from "./types.ts";

/** Excel's own short day and day with its time, which it shows as the country of its reader has them. */
const [DAY, MOMENT] = ["m/d/yyyy", "m/d/yyyy h:mm"];
/** The longest text a cell holds in Excel. */
const LONGEST = 32_767;
const tooLong = (text: string): string | null => (text.length > LONGEST ? `has ${text.length.toLocaleString("en-US")} characters, and a cell holds ${LONGEST.toLocaleString("en-US")}` : null);
/** The widest a column can be, in characters. */
const WIDEST = 255;

const short = (text: string): string => (text.length > 60 ? `${text.slice(0, 59)}…` : text);
const valueOf = (row: Readonly<Record<string, CellValue>>, heading: string): unknown => (Object.hasOwn(row, heading) ? row[heading] : null);
const isRecord = (row: NewSheet["rows"][number]): row is Readonly<Record<string, CellValue>> => !Array.isArray(row);

/** The columns as asked, or the names the rows have for theirs, in the order they first come. */
function columnsOf({ columns, rows }: NewSheet): NewColumn[] {
  if (columns !== undefined) return columns.map((c) => (typeof c === "string" ? { heading: c } : c));
  return [...new Set(rows.filter(isRecord).flatMap((r) => Object.keys(r)))].map((heading) => ({ heading }));
}

const shownAs = (value: number, format: string): string => {
  const r = renderNumber({ kind: "number", n: value }, format, false);
  return "shown" in r ? r.shown : String(value);
};

/** The value as a cell holds it, or why it is none. */
function cellOf(value: unknown, format: string | null): TableCell | null | string {
  if (value === null || value === undefined || value === "") return null;
  if (typeof value === "string") return tooLong(value) ?? { value, format, shown: value };
  if (typeof value === "boolean") return { value, format, shown: value ? "TRUE" : "FALSE" };
  if (typeof value === "number") return Number.isFinite(value) ? { value, format, shown: shownAs(value, format ?? "General") } : `is ${value}, which no cell holds`;
  const error = typeof value === "object" && "error" in value ? ERROR_VALUES.find((e) => e === value.error) : undefined;
  if (error !== undefined) return { value: { error }, format, shown: error };
  const date = typeof value === "object" && "date" in value && typeof value.date === "string" ? value.date : null;
  if (date === null) return 'is no value of a cell: words, a number, true or false, null, a day as { date: "2027-04-03" }, or a fault as { error: "#N/A" }';
  const serial = serialOfDate(date) ?? serialOfInstant(date);
  if (serial === null) return `"${date}" is no day that a cell holds: write it as { date: "2027-04-03" }`;
  const own = format ?? (date.includes("T") ? MOMENT : DAY);
  return { value: serial, format: own, shown: shownAs(serial, own) };
}

function sheetOf(sheet: NewSheet, at: number, refused: Refusal[]): TableSheet {
  const no = (code: string, said: string): void => void refused.push({ edit: at, code, said: `The sheet "${sheet.name}": ${said}.` });
  const columns = columnsOf(sheet);
  for (const { heading, format, width } of columns) {
    const problem = format === undefined ? null : formatUnread(format);
    if (problem !== null) no("format_unread", `"${short(format ?? "")}", the format of "${short(heading)}", is none that Excel reads (${problem}): write it as "#,##0.00", "d mmm yyyy" or 0 "kg"`);
    if (width !== undefined && !(width > 0 && width <= WIDEST)) no("wrong_width", `the column "${short(heading)}" cannot be ${width} characters wide, but more than 0 and up to ${WIDEST}`);
    const long = tooLong(heading);
    if (long !== null) no("wrong_kind", `the heading "${short(heading)}" ${long}`);
  }
  const places = new Map(columns.map((c, k) => [c.heading, k] as const));
  const width = sheet.rows.reduce((most, r) => (isRecord(r) ? most : Math.max(most, r.length)), columns.length);
  if (sheet.rows.length + 1 > MAX_ROWS) no("too_big", `it has ${sheet.rows.length} rows, and a sheet holds ${MAX_ROWS}`);
  if (width > MAX_COLS) no("too_big", `it has ${width} columns, and a sheet holds ${MAX_COLS}`);
  const first = columns.length === 0 ? 1 : 2;
  const rows = sheet.rows.map((row, r) => {
    const values: unknown[] = Array.from({ length: isRecord(row) ? columns.length : row.length }, (_, k) => (isRecord(row) ? valueOf(row, columns[k]?.heading ?? "") : row[k]));
    const lost = isRecord(row) ? Object.keys(row).filter((k) => !places.has(k)) : [];
    if (lost.length > 0) no("no_such_column", `row ${r + 1} has a value for "${lost[0]}", and no column is called that`);
    return values.map((v, k) => {
      const c = cellOf(v, columns[k]?.format ?? null);
      if (typeof c !== "string") return c;
      no("wrong_kind", `the value for ${columnLetters(k + 1)}${r + first} ${c}`);
      return null;
    });
  });
  const headings = columns.map(({ heading }): TableCell => ({ value: heading, format: null, shown: heading }));
  return { name: sheet.name, rows: columns.length === 0 ? rows : [headings, ...rows], header: columns.length === 0 ? null : 0, widths: columns.map((c) => c.width ?? null) };
}

export function bookNew({ sheets, author, now = new Date() }: BookNew): MadeBase | Refused {
  if (sheets.length === 0) return { ok: false, refused: [{ edit: null, code: "no_sheets", said: "`sheets` names none, and a workbook has one or more." }] };
  const refused: Refusal[] = [];
  const tables = sheets.map((s, k) => sheetOf(s, k, refused));
  if (refused.length > 0) return { ok: false, refused };
  const opened = openPackage(tableBook(tables), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error(`the new workbook does not open: ${opened.refusal.detail}`);
  const names = sheetNames(sheets.map((s) => s.name));
  const notes = sheets.flatMap(({ name }, k): Note[] => (names[k] === name ? [] : [{ code: "sheet_renamed", line: names[k] ?? null, said: `The sheet "${name}" is called "${names[k]}": Excel takes a name once, of at most 31 characters and without \\ / ? * [ ] and :.` }]));
  return { ok: true, format: "workbook", file: savePackage(authored(opened.doc, author ?? null, now)), notes };
}
