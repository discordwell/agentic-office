// A PDF's pages as units for a Word file, in the reader's reading order (core/pdf/read): headings, runs of text and
// tables, the running heads and page numbers (running.ts) left out. A bullet drawn apart from its words, as Word's "o"
// in another font or a browser's round one, goes with the line it stands beside, so each item is read from its own
// lines whatever block the reader put them in (items.ts).
import type { PageModel, TextLine } from "../../core/pdf/read/index.ts";
import type { RawTable } from "../book-from-pdf/raw.ts";
import type { Lane } from "./lanes.ts";
import { apartOf, type Apart, type Marker } from "./markers.ts";

export interface Unit {
  readonly k: "heading" | "text" | "item" | "table";
  /** From 1. */
  readonly page: number;
  readonly lines: readonly TextLine[];
  /** An item's. */
  readonly marker: Marker | null;
  /** The marker of the item a text is a further paragraph of. */
  readonly under: Marker | null;
  /** The structure element's type where the file is tagged: "H1", "P", "LI". */
  readonly tag: string | null;
  /** A table's cells as the reader of a page's tables has them, or that it has none; null for one read from its lines alone (grid.ts). */
  readonly table: RawTable | "no cells" | null;
  /** The column of its page it stands in, its lines where the first column's are; null for one across the page. */
  readonly lane: Lane | null;
  /** The lines that stand under one another with its own: its columns', or those of the page across them. */
  readonly among: readonly TextLine[];
}

/** A block of a page before its items are told apart: what the reader took it for, and the markers beside its lines. */
export interface RawUnit extends Pick<Unit, "page" | "lines" | "tag" | "table"> {
  readonly k: "heading" | "text" | "table";
  readonly kind: string;
  readonly apart: ReadonlyMap<TextLine, Apart>;
}

/** Whether a box drawn over it hides all of a line, which a reader of the page does not see. */
const hidden = (line: TextLine): boolean =>
  [...line.text].length > 0 && line.covered.reduce((text, c) => text + line.text.slice(c.from, c.to), "").replace(/\s/gu, "") === line.text.replace(/\s/gu, "");

/** A page's units in reading order, without the lines of its running heads and feet; a scanned page has none. */
export function pageUnits(page: PageModel, n: number, running: ReadonlySet<TextLine>): RawUnit[] {
  const linesOf = (of: readonly number[]): TextLine[] =>
    of.flatMap((i) => {
      const line = page.lines[i];
      return line === undefined || running.has(line) ? [] : [line];
    });
  // A table's lines have their own columns to stand in.
  const texts = page.blocks.filter((b) => b.kind !== "table" && b.kind !== "heading").flatMap((b) => linesOf(b.lines));
  const { of: apart, used } = apartOf(page, texts);
  return page.blocks.flatMap((b): RawUnit[] => {
    const k = b.kind === "heading" || b.kind === "table" ? b.kind : "text";
    // A hidden cell of a table keeps its place, empty.
    const lines = linesOf(b.lines).filter((l) => !used.has(l) && (k === "table" || !hidden(l)));
    return lines.length === 0 ? [] : [{ k, kind: b.kind, page: n, lines, tag: b.tag, table: null, apart }];
  });
}
