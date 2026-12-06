// What the Word session tells the render about a draft: its body's blocks in reading order and its text area.
// session/docx/layout.ts reads them from the draft.
import type { Margins } from "./place.ts";

export interface WordBlock {
  readonly anchor: string;
  readonly kind: "heading" | "paragraph" | "list_item" | "table" | "other";
  /** The match text; "" for a table or a block that shows none. */
  readonly text: string;
  /** A paragraph in a cell: its table's anchor and its row's, which a split row names; `header`: a row that repeats. */
  readonly cell: { readonly table: string; readonly row: string; readonly header: boolean } | null;
  /** The file starts a new page before it: its own page break before, or a page or section break before it. */
  readonly breaks: boolean;
  /** A paragraph kept with the next block, by its style or its own properties (w:keepNext). */
  readonly keep: boolean;
  /** A paragraph's space before, in points, by its style or its own properties; 0 for any other block. */
  readonly before: number;
}

export interface WordTable {
  readonly anchor: string;
  /** A row repeats at the top of each page: what follows a page break may be that row again. */
  readonly repeatsHeader: boolean;
}

export interface WordLayout {
  /** The body's blocks in reading order: tables, and every paragraph, those in cells too. */
  readonly blocks: readonly WordBlock[];
  readonly tables: readonly WordTable[];
  /** The text area, when every section of the body draws the same one; null otherwise. */
  readonly margins: Margins | null;
  /** The headers' and footers' paragraphs as place.ts runningText reads them, which tell a running line. */
  readonly running: readonly string[];
}
