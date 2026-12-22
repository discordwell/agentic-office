// Where a blank stands between two characters of a line: one the file draws, one PDFium puts between words the file sets
// apart, or a gap as wide as one.
import type { EngineChar, PlacedChar } from "./lines.ts";
import { scriptOf } from "./raised.ts";

const SPACE_GAP_EM = 0.22;

/** A letter of a script written to the left, as Hebrew's and Arabic's are. */
export const runsLeft = (ch: string): boolean =>
  /[\p{Script=Hebrew}\p{Script=Arabic}\p{Script=Syriac}\p{Script=Thaana}\p{Script=Nko}]/u.test(ch) && /\p{L}/u.test(ch);

export const isSpace = (ch: string): boolean => /^\s*$/u.test(ch);
/** PDFium's own characters between lines carry no object and no render mode. */
export const isGenerated = (c: EngineChar): boolean => c.obj === -1 && c.mode === -1;

/**
 * Whether the content draws a blank between two neighbours, one of them a letter that runs to the left: PDFium's order
 * goes from the right letter to the left one there, and round a number, so the blank is next to either.
 */
function blankBetween(a: PlacedChar, b: PlacedChar, all: readonly EngineChar[]): boolean {
  return [a.i - 1, a.i + 1, b.i - 1, b.i + 1].some((k) => {
    const c = all[k];
    if (c === undefined || c.ch !== " " || isGenerated(c)) return false;
    const mid = (c.rect.x0 + c.rect.x1) / 2;
    return a.dir === 0 && mid > a.to - 1 && mid < b.from + 1;
  });
}

/**
 * Whether a space separates two neighbours. Next to each other in PDFium's order, only a blank between them, which
 * PDFium generates for a word gap the content draws without one: a tight glyph box makes gaps unreliable. Out of
 * order, a gap wider than a quarter em.
 */
export function spaced(a: PlacedChar, b: PlacedChar, all: readonly EngineChar[]): boolean {
  const step = b.i - a.i;
  if (a.initial !== undefined) return a.initial.word;
  if (runsLeft(a.c.ch) || runsLeft(b.c.ch)) {
    const next = step <= -1 && step >= -3;
    if (blankBetween(a, b, all) || (next && all.slice(b.i + 1, a.i).some((c) => isSpace(c.ch)))) return true;
    return b.from - a.to > (next ? 0.8 : SPACE_GAP_EM) * Math.max(a.c.size, b.c.size);
  }
  // PDFium ends a line where a script leaves the baseline or the words go back to it: no space.
  const script = scriptOf(a, b) || scriptOf(b, a);
  if (step >= 1 && step <= 3 && !(script && all.slice(a.i + 1, b.i).every((c) => /^[\r\n]$/u.test(c.ch)))) {
    for (let k = a.i + 1; k < b.i; k++) if (isSpace(all[k]?.ch ?? "x")) return true;
    return b.from - a.to > 0.8 * Math.max(a.c.size, b.c.size);
  }
  return b.from - a.to > SPACE_GAP_EM * Math.max(a.c.size, b.c.size);
}
