// The words of a table's look the parser reads off a line: a table's look words, one list for a new table's line and an
// old one's (diff/table-line.ts, diff/looks.ts), which a [ ] line of them above rows makes that new table's line
// (file.ts tableHead), and a row's height, its [height …] before the row's first "|".
import { gutterOf, HEIGHT_FORMS, heightOf, widthsOf } from "@agentic-office/contracts/marks";
import type { RowHeight } from "@agentic-office/types";
import { spacingWord } from "../diff/styles.ts";
import type { Content, Slip } from "./line.ts";

/** The words of a table's look the guide and an old table's line show, besides its widths, rows, gutter and cells. */
export const TABLE_LOOK = {
  noLines: "no lines",
  fixed: "fixed columns",
  header: "header row",
  noHeader: "no header row",
  /** Every row but the last kept with the next. */
  kept: "kept on one page",
  /** The row before the last kept with the last alone. */
  last: "last rows kept",
  /** No row breaks across a page. */
  whole: "rows not split",
} as const;
const FIXED_WORDS: readonly string[] = Object.values(TABLE_LOOK);

/** A table's every cell paragraph's look, as styles.md words a paragraph's: "cells 6 pt after", "cells keep with next". */
export const CELLS = "cells ";
/** Every row kept with the next, the last too: the table keeps with the line after it. */
export const ALL = "cells keep with next";
export const isCellsWord = (w: string): boolean =>
  w.startsWith(CELLS) && spacingWord(w.slice(CELLS.length), {});

/** Every look word a table's line takes, as a refusal lists them (diff/table-line.ts, ao/refusal.ts). */
export const TABLE_TAKES: readonly string[] = [
  "widths N pt, N pt",
  TABLE_LOOK.fixed,
  TABLE_LOOK.noLines,
  TABLE_LOOK.header,
  TABLE_LOOK.noHeader,
  TABLE_LOOK.kept,
  TABLE_LOOK.last,
  TABLE_LOOK.whole,
  "cells N pt after",
  ALL,
  "rows 143.5 mm",
  "gutter 24 pt",
];

/**
 * A word of a table's look: one of TABLE_LOOK, widths N pt, N pt, rows 143.5 mm, every row's height, gutter N pt, the
 * room between its columns' words, or a cells word.
 */
export const isTableLook = (w: string): boolean =>
  FIXED_WORDS.includes(w) ||
  widthsOf(w) !== null ||
  heightOf(w, "rows") !== null ||
  gutterOf(w) !== null ||
  isCellsWord(w);

const SHADE = /(?:^|\s)shaded ([0-9A-Fa-f]{6})$/u;
/** A fill typed on a table's line, as "header shaded D9E2F3": its colour, upper-case; null for any other word. */
export const shadeOf = (w: string): string | null => SHADE.exec(w)?.[1]?.toUpperCase() ?? null;
/** Where a fill typed on a table's line goes, `row` the row's line with its cells filled. */
export const fillGoes = (row: string): string =>
  `a cell's fill goes first in that cell, in its [ ] on its row's line, as ${row}`;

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
