// How much of a letter the page still shows, run inside PDFium's worker. The list of a page's objects gives the box each
// takes and neither its shape nor where a picture is see-through, so what is drawn over a letter by its box may hide all
// of it, some or none. The page is drawn with and without the letters: what differs is what a person sees of them.
import type { WrappedPdfiumModule } from "@embedpdf/pdfium";
import type { LetterUnder } from "@agentic-office/contracts";
import { pagePixels, type PagePixels } from "./pdfium-draw.ts";

/** The long side of the drawings, in pixels. */
const LONG_SIDE = 800;
/** How far a pixel's ink stands from the paper around it before it tells of a letter. */
const INK = 0x30;
/** The same for a mark, as a watermark in light grey. */
const PALE = 0x08;
/** A page that takes longer than this to draw once, in milliseconds, is not drawn again: nothing is told of its letters. */
const SLOW = 1_500;
/** The share of a letter's box left out along each side, where what stands beside it reaches in. */
const EDGE = 0.15;

/** The bytes of the pixels in a letter's box, the first of each. */
function placesIn({ width, height, stride, scale }: PagePixels, { rect: r }: LetterUnder): number[] {
  const [dx, dy] = [EDGE * (r.x1 - r.x0), EDGE * (r.bottom - r.top)];
  const [x0, x1] = [Math.max(0, Math.floor((r.x0 + dx) * scale)), Math.min(width, Math.ceil((r.x1 - dx) * scale))];
  const [y0, y1] = [Math.max(0, Math.floor((r.top + dy) * scale)), Math.min(height, Math.ceil((r.bottom - dy) * scale))];
  const out: number[] = [];
  for (let y = y0; y < y1; y++) for (let x = x0; x < x1; x++) out.push(y * stride + x * 4);
  return out;
}

/** How far two drawings are apart at a pixel, by the colour that differs most. */
const apart = (a: Uint8Array, b: Uint8Array, at: number): number =>
  Math.max(...[0, 1, 2].map((k) => Math.abs((a[at + k] ?? 0) - (b[at + k] ?? 0))));

/** The share of a letter's ink that is seen: what `whole` shows of it against what `clear` does, each beside the same drawing without the letter. */
function shareOfInk(at: readonly number[], whole: readonly [PagePixels, PagePixels], clear: readonly [PagePixels, PagePixels], least: number): number | null {
  const [ink, seen] = [clear, whole].map(([withIt, without]) => at.map((p) => apart(withIt.bgrx, without.bgrx, p)));
  if (ink === undefined || seen === undefined || Math.max(0, ...ink) < least) return null;
  const sum = (of: readonly number[]): number => of.reduce((n, v) => n + v, 0);
  return Math.min(1, sum(seen) / sum(ink));
}

/** The share of a scanned letter's contrast with its paper that is left once all is drawn. */
function shareOfContrast(at: readonly number[], whole: PagePixels, clear: PagePixels): number | null {
  const light = ({ bgrx }: PagePixels, p: number): number => Math.min(bgrx[p] ?? 255, bgrx[p + 1] ?? 255, bgrx[p + 2] ?? 255);
  const before = at.map((p) => light(clear, p));
  const [least, most] = [Math.min(255, ...before), Math.max(0, ...before)];
  if (most - least < INK) return null;
  const inked = before.map((v) => v < (least + most) / 2);
  const contrast = (of: readonly number[]): number => {
    const mean = (dark: boolean): number => {
      const some = of.filter((_, k) => inked[k] === dark);
      return some.reduce((n, v) => n + v, 0) / Math.max(1, some.length);
    };
    return mean(false) - mean(true);
  };
  return Math.min(1, Math.max(0, contrast(at.map((p) => light(whole, p))) / contrast(before)));
}

/** Of each letter, the share the open page still shows; null where the letter has no ink to tell by. */
export function stillShown(l: WrappedPdfiumModule, page: number, letters: readonly LetterUnder[]): (number | null)[] {
  const drawn = letters.flatMap((c) => (c.obj === null ? [] : [c.obj]));
  const over = letters.flatMap((c) => c.over);
  const without = (objs: readonly number[]): PagePixels => {
    const handles = [...new Set(objs)].map((i) => l.FPDFPage_GetObject(page, i)).filter((o) => o !== 0);
    for (const o of handles) l.FPDFPageObj_SetIsActive(o, false);
    try {
      return pagePixels(l, page, LONG_SIDE);
    } finally {
      for (const o of handles) l.FPDFPageObj_SetIsActive(o, true);
    }
  };
  const from = performance.now();
  const whole = without([]);
  if (performance.now() - from > SLOW) return letters.map(() => null);
  const clear = over.length === 0 ? whole : without(over);
  const bare = drawn.length === 0 ? null : without(drawn);
  const letterless = bare === null ? null : ([bare, over.length === 0 ? bare : without([...drawn, ...over])] as const);
  return letters.map((c) => {
    const at = placesIn(whole, c);
    if (at.length === 0) return null;
    return c.obj === null || letterless === null
      ? shareOfContrast(at, whole, clear)
      : shareOfInk(at, [whole, letterless[0]], [clear, letterless[1]], c.pale === true ? PALE : INK);
  });
}
