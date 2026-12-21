// The text lines of a drawn PDF's pages, read through PDFium with the ones past a page's foot kept: LibreOffice writes
// a text that outgrows its page whole, the lines a reader never sees included, so one drawing tells where every line of
// it falls. A text is compared by its letters and digits alone: spacing, case, hyphens and marks differ between a file
// and its drawing.
import type { PdfEngine } from "@agentic-office/contracts";
import type { Rect } from "@agentic-office/types";
import { openPdfFile } from "../core/pdf/objects/index.ts";
import { linesOf, placedChars } from "../core/pdf/read/lines.ts";
import { displaySize, pageTree } from "../core/pdf/read/pages.ts";

export interface ReadLine {
  /** As it reads. */
  readonly text: string;
  /** Its letters and digits (lettersOf). */
  readonly letters: string;
  /** Points from the page's top left, y down. */
  readonly rect: Rect;
  /** The place of its first character in the order the page draws them. */
  readonly order: number;
}

export interface ReadPage {
  readonly w: number;
  readonly h: number;
  /** Every line, one past the page's foot too, in the order the page draws them. */
  readonly lines: readonly ReadLine[];
  /** The letters and digits on the page in the order it draws them, which keeps two texts that overlap apart. */
  readonly drawn: string;
}

/** Text as its letters and digits, each in its plainest form: "Café-crème, 2ﬁ" is "cafecreme2fi". */
export const lettersOf = (text: string): string =>
  text
    .normalize("NFKD")
    .toLowerCase()
    .replace(/[^\p{L}\p{N}]+/gu, "");

/** Each page's lines, or null when PDFium does not read the drawing. */
export async function readPages(pdf: Uint8Array, engine: PdfEngine): Promise<ReadPage[] | null> {
  const opened = await openPdfFile(pdf, engine);
  if (!opened.ok) return null;
  try {
    const pages: ReadPage[] = [];
    for (const [i, node] of pageTree(opened.doc).entries()) {
      const { w, h } = displaySize(node);
      const chars = await opened.engine.chars(i);
      const placed = placedChars(chars, { w, h: Number.POSITIVE_INFINITY, rotate: node.rotate });
      const lines = linesOf(chars, placed, new Map()).map((l) => ({
        text: l.text,
        letters: lettersOf(l.text),
        rect: l.rect,
        order: l.chars.reduce((first, c) => Math.min(first, c.i), Number.POSITIVE_INFINITY),
      }));
      const drawn = lettersOf(placed.filter((p) => p.c.rect.top < h).map((p) => p.c.ch).join(""));
      pages.push({ w, h, lines: lines.sort((a, b) => a.order - b.order), drawn });
    }
    return pages;
  } finally {
    opened.engine.close();
  }
}
