// The text lines of a drawn PDF's pages, read through PDFium with the ones past a page's foot kept: LibreOffice writes
// a text that outgrows its page whole, the lines a reader never sees included, so one drawing tells where every line of
// it falls. A text is compared by its letters and digits alone: spacing, case, hyphens and marks differ between a file
// and its drawing.
import type { PdfEngine } from "@agentic-office/contracts";
import type { ObjRef, Rect } from "@agentic-office/types";
import { fontFrom, type DrawFont } from "../core/pdf/fill/fonts.ts";
import type { ObjectDoc } from "../core/pdf/objects/index.ts";
import { fontRefs } from "../core/pdf/read/fonts.ts";
import { linesOf, placedChars, type PlacedChar } from "../core/pdf/read/lines.ts";
import { openPdf } from "../core/pdf/read/open.ts";
import { displaySize, pageTree, type PageNode } from "../core/pdf/read/pages.ts";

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

/** A text as one drawing operation shows it: a workbook's cell, or a line of it. */
export interface ReadPiece {
  readonly text: string;
  /** Its size in points. */
  readonly pt: number;
  readonly rect: Rect;
}

export interface ReadPage {
  readonly w: number;
  readonly h: number;
  /** Every line, one past the page's foot too, in the order the page draws them. */
  readonly lines: readonly ReadLine[];
  /** The letters and digits on the page in the order it draws them, which keeps two texts that overlap apart. */
  readonly drawn: string;
  /** The font each letter of `drawn` is drawn in, as the PDF names it. */
  readonly fonts: readonly string[];
  /** The places in `drawn` where a text drawn as one starts. */
  readonly starts: ReadonlySet<number>;
  /** The fonts the page may draw with. */
  readonly held: readonly DrawFont[];
  /** Each text drawn on the page, in the order it draws them, with no space in it. */
  readonly pieces: readonly ReadPiece[];
}

/** Text as its letters and digits, each in its plainest form: "Café-crème, 2ﬁ" is "cafecreme2fi". */
export const lettersOf = (text: string): string =>
  text
    .normalize("NFKD")
    .toLowerCase()
    .replace(/[^\p{L}\p{N}]+/gu, "");

/** The characters of each text object together. */
function piecesOf(chars: readonly PlacedChar[]): ReadPiece[] {
  const out: { text: string; pt: number; rect: Rect }[] = [];
  let object = Number.NaN;
  for (const { c } of chars) {
    const last = out.at(-1);
    if (last === undefined || c.obj !== object) out.push({ text: c.ch, pt: c.size, rect: c.rect });
    else {
      last.text += c.ch;
      last.rect = {
        x0: Math.min(last.rect.x0, c.rect.x0),
        top: Math.min(last.rect.top, c.rect.top),
        x1: Math.max(last.rect.x1, c.rect.x1),
        bottom: Math.max(last.rect.bottom, c.rect.bottom),
      };
    }
    object = c.obj;
  }
  return out;
}

/** The font of each letter the page draws, and where each text object starts among them. */
function lettersDrawn(chars: readonly PlacedChar[]): Pick<ReadPage, "drawn" | "fonts" | "starts"> {
  const fonts: string[] = [];
  const starts = new Set<number>();
  let object = Number.NaN;
  for (const { c } of chars) {
    if (c.obj !== object) starts.add(fonts.length);
    object = c.obj;
    for (let k = lettersOf(c.ch).length; k > 0; k--) fonts.push(c.font);
  }
  return { drawn: lettersOf(chars.map(({ c }) => c.ch).join("")), fonts, starts };
}

/** The fonts each page's resources name, each read once for the file. */
function fontsHeld(doc: ObjectDoc): (page: PageNode) => DrawFont[] {
  const read = new Map<ObjRef, DrawFont | null>();
  return ({ resources }) =>
    [...fontRefs(doc, resources)].flatMap(([ref, name]) => {
      if (!read.has(ref)) read.set(ref, fontFrom(doc, name, { t: "ref", v: ref }));
      return read.get(ref) ?? [];
    });
}

/** Each page's lines, or null when PDFium does not read the drawing. */
export async function readPages(pdf: Uint8Array, engine: PdfEngine): Promise<ReadPage[] | null> {
  const opened = await openPdf(pdf, engine);
  if (!opened.ok) return null;
  try {
    const pages: ReadPage[] = [];
    const held = fontsHeld(opened.doc);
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
      const on = placed.filter((p) => p.c.rect.top < h);
      const ordered = lines.sort((a, b) => a.order - b.order);
      pages.push({ w, h, lines: ordered, ...lettersDrawn(on), held: held(node), pieces: piecesOf(on) });
    }
    return pages;
  } finally {
    opened.engine.close();
  }
}
