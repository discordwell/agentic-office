// The pages of a PDF whose lower part is empty because the picture that comes next did not fit there and was set at the
// head of the next page, with the text after it: the text could have run on before the picture. A page that ends a
// chapter, or that is followed by a heading, is empty for another reason.
import type { Rect } from "@agentic-office/types";
import { displaySize, type PageModel, type PdfModel, type TextLine } from "../../core/pdf/read/index.ts";

export interface Hole {
  /** The page's place in the file, from 0. */
  readonly page: number;
  /** The share of the page's text area, from its foot up, that is empty. */
  readonly share: number;
}

/** The least share that is seen as a hole. */
const HOLE = 0.33;
/** The least share of the page's height a picture takes that leaves one. */
const TALL = 0.15;
/** Fewer pages than this show no usual foot. */
const PAGES = 3;
/** The fewest letters of a paragraph that could have run on. */
const RUNS_ON = 120;
/** Drawn lines and shapes this many are a picture. */
const DRAWN = 8;
/** So many lines of text among them, each this many letters long, are the page's words with boxes or rules of their own. */
const WORDED = { lines: 3, letters: 60 };
const RUNNING: ReadonlySet<string> = new Set(["header", "footer", "page_number"]);

interface Laid {
  readonly high: number;
  /** Where its content starts and ends, its running lines left out. */
  readonly top: number;
  readonly foot: number;
  readonly letters: number;
}

/** A page's own lines, without those that run in its margins. */
function linesOf(p: PageModel): TextLine[] {
  const running = new Set(p.blocks.filter((b) => RUNNING.has(b.kind)).flatMap((b) => b.lines));
  const { h } = displaySize(p);
  return p.lines.filter((l, k) => !running.has(k) && !l.invisible && l.text.trim() !== "" && l.base > 0.07 * h && l.base < 0.92 * h);
}
const drawnOn = (p: PageModel): Rect[] => {
  const { h } = displaySize(p);
  return [...p.images.map((i) => i.rect), ...p.fills, ...p.strokes].filter((r) => r.bottom > 0.07 * h && r.top < 0.92 * h);
};

function laidOn(p: PageModel): Laid | null {
  const { h: high } = displaySize(p);
  const lines = linesOf(p);
  const all = [...lines.map((l) => l.rect), ...drawnOn(p)];
  if (all.length === 0 || p.text !== "real") return null;
  return { high, top: Math.min(...all.map((r) => r.top)), foot: Math.max(...all.map((r) => r.bottom)), letters: lines.reduce((n, l) => n + l.text.length, 0) };
}

/** How high the picture at the head of a page is, from the page's first content to the text after it; null for a page that starts otherwise. */
function pictureHead(p: PageModel, top: number): number | null {
  const { h } = displaySize(p);
  const text = p.blocks.filter((b) => (b.kind === "paragraph" || b.kind === "list_item") && b.text.length >= RUNS_ON).toSorted((a, b) => a.rect.top - b.rect.top)[0];
  if (text === undefined) return null;
  const above = (r: Rect): boolean => r.bottom <= text.rect.top + 2;
  const images = p.images.map((i) => i.rect).filter((r) => above(r) && r.bottom - r.top >= TALL * h);
  const drawn = [...p.fills, ...p.strokes].filter(above);
  const [from, to] = [Math.min(...drawn.map((r) => r.top)), Math.max(...drawn.map((r) => r.bottom))];
  const worded = p.lines.filter((l) => l.text.length >= WORDED.letters && l.rect.top >= from && l.rect.bottom <= to).length >= WORDED.lines;
  const shapes = drawn.length < DRAWN || worded || to - from < TALL * h ? [] : [{ x0: 0, x1: 0, top: from, bottom: to }];
  const [first] = [...images, ...shapes].toSorted((a, b) => a.top - b.top);
  if (first === undefined) return null;
  const between = p.blocks.filter((b) => b.rect.top < text.rect.top);
  const headed = between.some((b) => b.kind === "table" || (b.kind === "heading" && (b.rect.top < first.top || b.rect.top > first.bottom - 2)));
  return headed || first.top - top > 0.06 * h ? null : text.rect.top - top;
}

export function holesIn({ pages }: PdfModel): Hole[] {
  const laid = pages.map(laidOn);
  const feet = laid.flatMap((l) => (l === null ? [] : [l.foot / l.high])).toSorted((a, b) => a - b);
  const usual = feet[Math.floor(0.7 * feet.length)] ?? 0;
  if (feet.length < PAGES) return [];
  return pages.flatMap((_, k): Hole[] => {
    const [own, next, after] = [laid[k] ?? null, laid[k + 1] ?? null, pages[k + 1]];
    if (own === null || next === null || after === undefined || own.high !== next.high || own.letters < RUNS_ON) return [];
    const [foot, empty] = [usual * own.high, usual * own.high - own.foot];
    const picture = pictureHead(after, next.top);
    const share = empty / (foot - Math.min(own.top, next.top));
    return picture === null || share < HOLE || picture < empty ? [] : [{ page: k, share }];
  });
}
