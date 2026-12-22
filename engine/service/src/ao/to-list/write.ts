// A list's file: UTF-8 with the mark by which Excel knows it, a line a row, quotes round a value that holds a
// separator, a quote or a line break (RFC 4180).
import { listRows, SEPARATORS, type Separator } from "../from-list/rows.ts";
import { listText } from "../from-list/text.ts";
import type { Grid } from "./grid.ts";

export function listBytes(grid: Grid, separator: Separator): Uint8Array {
  const mark = SEPARATORS[separator];
  const value = (s: string): string => (s.includes(mark) || /["\n]|^\s|\s$/u.test(s) ? `"${s.replaceAll('"', '""')}"` : s);
  const text = grid.cells.map((row) => `${row.map((c) => value(c?.text ?? "")).join(mark)}\r\n`).join("");
  return new TextEncoder().encode(`\uFEFF${text}`);
}

/** The values the file holds that are not the cells', by where the cell stands: a line each, or null for no list. */
export function unlike(bytes: Uint8Array, grid: Grid, separator: Separator, place: (row: number, col: number) => string): string[] | null {
  const read = listText(bytes);
  if (read === null) return null;
  const { rows } = listRows(read.text, separator, separator);
  const wrong = grid.cells.flatMap((row, r) =>
    row.flatMap((c, k) => ((rows[r]?.[k] ?? "") === (c?.text ?? "") ? [] : [`${place(grid.rows[r] ?? 0, grid.cols[k] ?? 0)} "${c?.text ?? ""}"`])),
  );
  return rows.length > grid.cells.length ? [...wrong, `${rows.length - grid.cells.length} more rows`] : wrong;
}
