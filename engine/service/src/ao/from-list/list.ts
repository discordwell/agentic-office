// A list in a text file read as a sheet: its letters, its rows, the row that heads its columns, and each column's
// values as a workbook should hold them.
import { columnLetters } from "@agentic-office/types";
import { readColumn, word, type ColumnNote, type ListCell } from "./columns.ts";
import { dayOf } from "./dates.ts";
import { markOf, numberOf } from "./numbers.ts";
import { listRows, type Separator } from "./rows.ts";
import type { DecimalMark, ListSettings } from "./settings.ts";
import { listText, type ListText } from "./text.ts";

export interface ListColumn {
  readonly letters: string;
  /** What its header says, or null where it has none. */
  readonly name: string | null;
  readonly notes: readonly ColumnNote[];
}

export interface ListRead {
  readonly rows: readonly (readonly (ListCell | null)[])[];
  /** The header's row, from 0, or null for a list that has none. */
  readonly header: number | null;
  readonly columns: readonly ListColumn[];
  readonly separator: Separator;
  readonly text: Pick<ListText, "as" | "odd">;
  /** The rows, from 0, with more or fewer values than the rest have. */
  readonly uneven: { readonly rows: readonly number[]; readonly most: number };
  readonly unclosed: readonly number[];
}

const isFilled = (v: string): boolean => v.trim() !== "";
const YEAR = /^(?:19|20)\d\d$/u;

/** A value that names a column: words, none that reads as a number or a day. */
const isLabel = (v: string): boolean =>
  !isFilled(v) || (numberOf(v, "point") === null && !/^\d+$/u.test(v.trim()) && dayOf(v, "day") === null && dayOf(v, "month") === null);

/** The width most rows have, by the values they write. */
function widthOf(rows: readonly (readonly string[])[]): number {
  const times = new Map<number, number>();
  for (const r of rows) if (r.some(isFilled)) times.set(r.length, (times.get(r.length) ?? 0) + 1);
  return [...times].sort((a, b) => b[1] - a[1] || b[0] - a[0])[0]?.[0] ?? 0;
}

const LOOKED = 10;

/**
 * The row that heads the columns: the first that fills half of them or more, where each value names one, a year among
 * them beside a word. A title above it, or a line of when the list was made, fills fewer.
 */
function headerOf(rows: readonly (readonly string[])[], width: number): number | null {
  const at = rows.findIndex((r) => r.filter(isFilled).length * 2 >= width);
  const row = rows[at];
  if (row === undefined || at >= LOOKED || at === rows.length - 1) return null;
  const labels = row.filter((v) => isFilled(v) && isLabel(v)).length;
  return labels > 0 && row.every((v) => isLabel(v) || YEAR.test(v.trim())) ? at : null;
}

/** The decimal mark of the whole file, for columns that tell none: the one its other columns tell, if they agree. */
function fileMark(columns: readonly (readonly string[])[], separator: Separator): DecimalMark | null {
  const told = new Set(columns.map((c) => markOf(c.map((v) => v.trim()))).filter((m) => m !== null));
  const [one] = told;
  // Where the comma is the decimal mark, a list is cut at semicolons: with none to tell, either may be meant.
  if (one === undefined) return separator === "semicolon" ? null : "point";
  return told.size === 1 && one !== "both" ? one : null;
}

/** The list's cells, or null for bytes that are no text. */
export function readList(bytes: Uint8Array, usual: Separator, settings: ListSettings): ListRead | null {
  const text = listText(bytes);
  if (text === null) return null;
  const { rows, separator, unclosed } = listRows(text.text, settings.separator, usual);
  const width = widthOf(rows);
  const header = settings.header ? headerOf(rows, width) : null;
  const first = header === null ? 0 : header + 1;
  const body = rows.slice(first);
  const wide = rows.reduce((n, r) => Math.max(n, r.findLastIndex(isFilled) + 1), 0);
  const columns = Array.from({ length: wide }, (_, k) => body.map((r) => r[k] ?? ""));
  const mark = settings.decimal ?? fileMark(columns, separator);
  const read = columns.map((c) => readColumn(c, mark, settings));
  const above = (row: readonly string[], at: number): (ListCell | null)[] =>
    Array.from({ length: wide }, (_, k) => {
      const raw = row[k] ?? "";
      if (!isFilled(raw)) return null;
      return at === header && !YEAR.test(raw.trim()) ? word(raw) : (readColumn([raw], mark, settings).cells[0] ?? null);
    });
  const uneven = rows.flatMap((r, k) => (k >= first && r.some(isFilled) && r.length !== width ? [k] : []));
  return {
    rows: [...rows.slice(0, first).map(above), ...body.map((_, r) => read.map((c) => c.cells[r] ?? null))],
    header,
    columns: read.map((c, k) => {
      const name = header === null ? "" : (rows[header]?.[k] ?? "").replace(/\s+/gu, " ").trim();
      return { letters: columnLetters(k + 1), name: name === "" ? null : name, notes: c.notes };
    }),
    separator,
    text: { as: text.as, odd: text.odd },
    uneven: { rows: uneven, most: width },
    unclosed,
  };
}
