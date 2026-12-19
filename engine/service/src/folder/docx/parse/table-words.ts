// The words of a table's look the parser reads off a line: a new table's look words, which a [ ] line of them above new
// rows makes that table's line (file.ts tableHead), and a row's height, its [height …] before the row's first "|".
import { gutterOf, HEIGHT_FORMS, heightOf, widthsOf } from "@agentic-office/contracts/marks";
import type { RowHeight } from "@agentic-office/types";
import type { Content, Slip } from "./line.ts";

/** The words a new table's line takes besides a table style's name, its widths and its rows' height (table-line.ts). */
export const TABLE_LOOKS = [
  "fixed columns",
  "no lines",
  "header row",
  "no header row",
  "kept on one page",
] as const;

/** Every look word a table's line takes, as a refusal lists them (table-line.ts, ao/refusal.ts). */
export const TABLE_TAKES: readonly string[] = ["widths N pt, N pt", ...TABLE_LOOKS, "rows 143.5 mm", "gutter 24 pt"];

/**
 * A word of a new table's look: one of TABLE_LOOKS, widths N pt, N pt, rows 143.5 mm, every row's height, or gutter N
 * pt, the room between its columns' words.
 */
export const isTableLook = (w: string): boolean =>
  (TABLE_LOOKS as readonly string[]).includes(w) ||
  widthsOf(w) !== null ||
  heightOf(w, "rows") !== null ||
  gutterOf(w) !== null;

/** A row line's [ ] of height words before its first "| ". */
export const ROW_LEAD: RegExp = /^\[((?:height|rows)\b[^\]]*)\] (?=\| )/u;

/**
 * A row line's [ ] before its first "| ", which holds the row's height: the height and the row after it, or the slip of
 * a [ ] of height words in no form a save reads; null for a line that starts with no such [ ], whose other words
 * before a row are refused as a row's look (diff/problems.ts rowLineSaid).
 */
export function rowLead(
  content: string,
): { readonly height: RowHeight; readonly rest: string; readonly slip: null } | {
  readonly content: null;
  readonly slip: Slip;
} | null {
  const m = ROW_LEAD.exec(content);
  if (m === null) return null;
  const words = m[1] ?? "";
  const height = heightOf(words, "height");
  if (height !== null) return { height, rest: content.slice(m[0].length), slip: null };
  const said = `[${words}] before a row's first | is not written: a row's line takes there ${HEIGHT_FORMS}.`;
  return { content: null, slip: { code: "line_unparsed", said, instead: content.slice(m[0].length) } };
}

/** A row's content with the height its line's [ ] gives it. */
export function withHeight(
  read: { readonly content: Content | null; readonly slip: Slip | null },
  height: RowHeight,
): { readonly content: Content | null; readonly slip: Slip | null } {
  const c = read.content;
  return c?.k === "row" ? { content: { ...c, height }, slip: read.slip } : read;
}
