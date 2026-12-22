// What kind of block a run of lines is, from its text, size, weight and place: a list marker, a caption word, a
// heading set apart by size, weight, capitals or italics, small print beside or below the body, or a page number at
// the top or bottom of the text. Headers and footers need the other pages too (repeats.ts); tables are found first
// (tables.ts). Inferred rules.
import type { PdfBlockKind } from "@agentic-office/contracts";
import type { LineInfo } from "./lines.ts";

/** A list item's marker: a bullet, or a number, letter or roman numeral with "." or ")" or in parentheses. */
export const LIST_MARKER: RegExp =
  /^(?:[•◦▪▫‣⁃●○■□\-–—*]|\(?\d{1,3}[.)]|\(?[a-zA-Z][.)]|\((?:[ivxlc]+|[IVXLC]+|\d{1,3}|[a-zA-Z])\))\s/u;
/** A text with the quotation marks an amending text opens with left off: its marker may follow them. */
export const unquoted = (text: string): string => text.replace(/^[‘’“”„‚'"«»]+/u, "");
/** A caption's first words: "Table 2", "Fig. 4". */
export const CAPTION: RegExp = /^(?:figure|fig\.|table|exhibit|chart|map|photo|plate)\s+[\dIVXivx]/iu;
// A section's number and the page's within it, "3-4" or "A-3", is a page number too.
const PAGE_NUMBER =
  /^(?:page\s+)?(?:\d{1,4}|[ivxlcIVXLC]{1,7})(?:\s*(?:\/|of)\s*\d{1,4})?$|^[-–—]\s*\d{1,4}\s*[-–—]$|^(?:\d{1,3}|[A-Z])[-–.]\d{1,4}$/iu;
const ROMAN_HEADING = /^[IVX]{1,5}\.?$/u;
// The top and bottom eighth of the page's text, where running heads and page numbers sit (inferred).
export const BAND: number = 0.12;
const HEADING_RATIO = 1.2;
export const SMALL_RATIO: number = 0.9;

/** Where the body of a page is: its usual size, the column it fills, and the extent of all its text. */
export interface PageLayout {
  readonly body: number;
  readonly mainX0: number;
  readonly mainX1: number;
  readonly bodyBottom: number;
  readonly textTop: number;
  readonly textBottom: number;
}

export function layoutOf(lines: readonly LineInfo[], body: number): PageLayout {
  const main = lines.filter((l) => Math.abs(l.size - body) < 0.5);
  const all = lines.length > 0 ? lines : main;
  const min = (xs: readonly number[]): number => (xs.length === 0 ? 0 : Math.min(...xs));
  const max = (xs: readonly number[]): number => (xs.length === 0 ? 0 : Math.max(...xs));
  // The body's column from the tenth and ninetieth percentiles: one body-size line run into a margin moves no edge.
  const at = (xs: readonly number[], q: number): number =>
    [...xs].sort((a, b) => a - b)[Math.floor(q * (xs.length - 1))] ?? 0;
  return {
    body,
    mainX0: at(
      main.map((l) => l.rect.x0),
      0.1,
    ),
    mainX1: at(
      main.map((l) => l.rect.x1),
      0.9,
    ),
    bodyBottom: max(main.map((l) => l.rect.bottom)),
    textTop: min(all.map((l) => l.rect.top)),
    textBottom: max(all.map((l) => l.rect.bottom)),
  };
}

export interface BlockFacts {
  readonly lines: readonly LineInfo[];
  readonly text: string;
  readonly layout: PageLayout;
}

const letters = (text: string): string => text.replace(/[^\p{L}]/gu, "");
export const isCaps = (text: string): boolean => {
  const l = letters(text);
  return l.length >= 4 && l === l.toUpperCase() && l !== l.toLowerCase();
};
const sizeOf = (lines: readonly LineInfo[]): number => {
  let best = 0;
  let size = 0;
  for (const l of lines) {
    if (l.text.length > best) [best, size] = [l.text.length, l.size];
  }
  return size;
};
const extent = (
  b: Pick<BlockFacts, "lines">,
): { x0: number; x1: number; top: number; bottom: number } => ({
  x0: Math.min(...b.lines.map((l) => l.rect.x0)),
  x1: Math.max(...b.lines.map((l) => l.rect.x1)),
  top: Math.min(...b.lines.map((l) => l.rect.top)),
  bottom: Math.max(...b.lines.map((l) => l.rect.bottom)),
});

/** In the top or bottom band of the page's text. */
export function bandOf(b: Pick<BlockFacts, "lines" | "layout">): "top" | "bottom" | null {
  const { top, bottom } = extent(b);
  const span = Math.max(1, b.layout.textBottom - b.layout.textTop);
  if (bottom <= b.layout.textTop + BAND * span) return "top";
  if (top >= b.layout.textBottom - BAND * span) return "bottom";
  return null;
}

export const isPageNumber = (text: string): boolean => PAGE_NUMBER.test(text.trim());

const FOOTNOTE = /^(?:\d{1,3}\)?|[*†‡§])\s/u;

/**
 * Small print where notes, stamps and footnotes sit: beside the body's column, in the top or bottom eighth of the
 * page's text, or below the body when it opens with a footnote's mark.
 */
function aside(b: BlockFacts, text: string, size: number): boolean {
  if (size > SMALL_RATIO * b.layout.body) return false;
  const e = extent(b);
  const { mainX0, mainX1, bodyBottom } = b.layout;
  const beside = e.x1 <= mainX0 + 2 || e.x0 >= mainX1 - 2;
  return beside || bandOf(b) !== null || (e.top >= bodyBottom && FOOTNOTE.test(`${text} `));
}

const words = (text: string): number => text.split(" ").length;
const short = (b: BlockFacts, lines = 3, most = 24): boolean =>
  b.lines.length <= lines && words(b.text) <= most && !/[,;]$/u.test(b.text);

function heading(b: BlockFacts, text: string, size: number, small: boolean): boolean {
  if (size >= HEADING_RATIO * b.layout.body && short(b)) return true;
  const bold = b.lines.every((l) => l.bold);
  if (short(b) && words(text) <= 14 && isCaps(text) && (bold || words(text) >= 3)) return true;
  if (bold && short(b, 5, 40) && !small) return true;
  if (ROMAN_HEADING.test(text)) return true;
  const italicLine = b.lines.length === 1 && b.lines.every((l) => l.italic);
  return italicLine && words(text) <= 10 && !/[.:,;]$/u.test(text);
}

/**
 * Whether a block opens with a list item's marker, after the quotation marks an amending text sets before it. A marker
 * set small and raised ("„²⁾", a footnote's "¹⁾") is a note's mark, not an item's.
 */
function marked(b: BlockFacts, text: string): boolean {
  const bare = unquoted(text);
  if (!LIST_MARKER.test(`${bare} `) || isPageNumber(text)) return false;
  const first = b.lines[0];
  const mark = first?.chars[text.length - bare.length];
  return first === undefined || mark === undefined || mark.c.size >= 0.8 * first.size;
}

/** The kind of a block that is no table and no repeated header or footer. */
export function kindOf(b: BlockFacts): PdfBlockKind {
  const text = b.text.trim();
  const size = sizeOf(b.lines);
  const small = aside(b, text, size);
  if (bandOf(b) !== null && isPageNumber(text)) return "page_number";
  if (CAPTION.test(text) && b.lines.length <= 3) return "caption";
  if (heading(b, text, size, small)) return "heading";
  if (marked(b, text)) return "list_item";
  return small ? "other" : "paragraph";
}
