// page-order.md: a PDF's pages in order, one a line, each with its size, where it came from when a page list brought
// it in while the folder lives, and ao's finding: how many words it has and its first ones, or for a page with no
// words what its drawing holds. `blank` is said only of a page with no words and no ink when the engine draws it; a
// scan or a drawing with no words is never blank, and a scanned empty page with specks says so. The lines' forms are
// read back by page-lines.ts.
import type { PdfProjection } from "@agentic-office/contracts";
import { decodePng } from "../../core/pdf/projection/index.ts";

/**
 * Where a page came from when the folder's page list brought it in: the file's name and the page's number there, or
 * for a drawn file what the page holds of it ("slides 4-6").
 */
export interface Brought {
  readonly file: string;
  readonly page: number;
  readonly what?: string | undefined;
}

/** One page as page-order.md lays it out. */
export interface PageEntry {
  readonly anchor: string;
  readonly page: number;
  readonly from: Brought | null;
  /** The finding the line ends with: "blank", "212 words: ...". */
  readonly found: string;
}

/** A pixel this dark or darker is ink; paper, its grain and a scan's grey are lighter. */
const INK = 160;
/** Ink on less of the page than this, with no words, is specks: "almost no ink". */
const SPECKS = 0.001;

/** The share of a drawn page's pixels that are ink. */
export function inkShare(png: Uint8Array): number {
  const { width, height, rgb } = decodePng(png);
  let ink = 0;
  for (let i = 0; i + 2 < rgb.length; i += 3) {
    const y = 0.299 * (rgb[i] ?? 255) + 0.587 * (rgb[i + 1] ?? 255) + 0.114 * (rgb[i + 2] ?? 255);
    if (y <= INK) ink++;
  }
  return width * height === 0 ? 0 : ink / (width * height);
}

/** The words a page's text blocks hold, in reading order; a form's area holds its titles, then its count of fields. */
export const pageWords = (page: PdfProjection["pages"][number]): string[] =>
  page.blocks
    .flatMap((b) => (b.kind === "form_area" ? b.text.split(" · ").slice(0, -1) : [b.text]))
    .flatMap((t) => t.split(/\s+/u))
    .filter((w) => w !== "");

const FIRST = 7;
const percent = (share: number): string =>
  share >= 0.01
    ? `${Math.round(share * 100)}%`
    : share >= 0.0001
      ? `${(share * 100).toFixed(share >= 0.001 ? 1 : 2)}%`
      : "less than 0.01%";

type Page = PdfProjection["pages"][number];

/**
 * ao's finding on a page: its words, or what ink it has, `ink` null when the page was not drawn. Blank needs both: the
 * engine reads nothing drawn on it but white, and no pixel of its drawing is ink. A scan is never blank.
 */
export function finding(page: Page, ink: number | null): string {
  const words = pageWords(page);
  if (words.length > 0) {
    const first = words.slice(0, FIRST).join(" ");
    const fields = page.fields === 0 ? "" : `, ${page.fields} form ${page.fields === 1 ? "field" : "fields"}`;
    return `${words.length} ${words.length === 1 ? "word" : "words"}${fields}: "${first}${words.length > FIRST ? "…" : ""}"`;
  }
  if (ink === null) return "no words; not drawn, so not known to be blank";
  if (ink === 0 && page.blank && page.text !== "scanned") return "blank";
  const what = page.text === "scanned" ? "a scan" : "a picture or drawing";
  if (ink === 0) return `no words, almost no ink: ${what}, nothing dark on it`;
  if (ink < SPECKS) return `no words, almost no ink: ${what}, specks on ${percent(ink)} of it`;
  return `no words: ${what}, ink on ${percent(ink)} of it`;
}

const ALPHABET = "0123456789abcdefghjkmnpqrstvwxyz";

/** A line's anchor: six characters drawn from the version and the page, the same at every layout of that version. */
function anchorOf(version: string, page: number, taken: Set<string>): string {
  for (let salt = 0; ; salt++) {
    let h = 0x811c9dc5;
    let g = 0x01000193;
    for (const c of `${version}:${page}:${salt}`) {
      h = Math.imul(h ^ c.charCodeAt(0), 0x01000193) >>> 0;
      g = Math.imul(g ^ c.charCodeAt(0), 0x5bd1e995) >>> 0;
    }
    let a = "";
    for (let k = 0; k < 6; k++) a += ALPHABET[((k < 3 ? h : g) >>> ((k % 3) * 5)) & 31];
    if (!taken.has(a)) {
      taken.add(a);
      return a;
    }
  }
}

const HEAD = [
  "# The pages in order, one a line; a save writes the order the lines give.",
  "# Delete a line: that page is taken out. Move a line: the page moves there.",
  "# End a line `· turn right`, `· turn left` or `· turn over`: the page turns as a reader sees it.",
  '# A new line `all of "other.pdf"`, `pages 2-5 of "other.pdf"` or `page 3 of "other.pdf"` brings those pages in there.',
  '# A Word file, workbook or deck comes in drawn as pages: `all of "talk.pptx" · 3 slides a page, lines for notes`.',
  '# Its settings after `·`: a deck\'s `slides with notes`, `A4`, `hidden slides too`; a workbook\'s `sheets "A", "B"`, `as set`; `with changes`.',
  "# blank: no words and no ink. A page with words shows how many and its first ones.",
];

export const pageLine = (e: PageEntry, size: string): string =>
  `{${e.anchor}} page ${e.page} · ${size}${e.from === null ? "" : ` · from "${e.from.file}" ${e.from.what ?? `page ${e.from.page}`}`} · ${e.found}`;

/**
 * page-order.md for the file as the projection reads it: `ink` the share of each page's pixels that are ink (null where
 * the page was not drawn), `from` where a page came from while the folder lives.
 */
export function pageOrderFile(
  x: PdfProjection,
  version: string,
  ink: ReadonlyMap<number, number>,
  from: readonly (Brought | null)[],
): { readonly text: string; readonly entries: PageEntry[] } {
  const taken = new Set<string>();
  const entries = x.pages.map((p) => ({
    anchor: anchorOf(version, p.page, taken),
    page: p.page,
    from: from[p.page - 1] ?? null,
    found: finding(p, ink.get(p.page) ?? null),
  }));
  const lines = entries.map((e, i) => pageLine(e, x.pages[i]?.size ?? ""));
  return { text: `${[...HEAD, ...lines].join("\n")}\n`, entries };
}
