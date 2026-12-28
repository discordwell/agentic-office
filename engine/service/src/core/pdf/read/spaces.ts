// Where a blank stands between two characters of a line: one the file draws, one PDFium puts between words the file sets
// apart, or a gap as wide as one.
import type { EngineChar, PlacedChar } from "./lines.ts";
import { runsLeft } from "../../styles/direction.ts";
import { scriptOf } from "./raised.ts";

const SPACE_GAP_EM = 0.22;

/** Whether it is one of the letters, figures and marks of ASCII, as most of a page's are: none is a blank. */
const isPlain = (ch: string): boolean => ch.length === 1 && ch > " " && ch < "\u007f";
export const isSpace = (ch: string): boolean => !isPlain(ch) && /^\s*$/u.test(ch);
/** PDFium's own characters between lines carry no object and no render mode. */
export const isGenerated = (c: EngineChar): boolean => c.obj === -1 && c.mode === -1;

/**
 * Whether the content draws a blank between two neighbours, one of them a letter that runs to the left or beside one:
 * PDFium's order goes from the right letter to the left one there, and round a number or a bracket, so the blank is
 * next to either. One with no width marks the step between two words, where a colon drawn apart can stand too.
 */
function blankBetween(a: PlacedChar, b: PlacedChar, all: readonly EngineChar[]): boolean {
  const narrow = b.from - a.to < 0.2 * Math.max(a.c.size, b.c.size);
  return [a.i - 1, a.i + 1, b.i - 1, b.i + 1].some((k) => {
    const c = all[k];
    if (c === undefined || c.ch !== " " || isGenerated(c) || (narrow && c.rect.x1 <= c.rect.x0)) return false;
    const mid = (c.rect.x0 + c.rect.x1) / 2;
    return a.dir === 0 && mid > a.to - 1 && mid < b.from + 1;
  });
}

/** Whether a letter that runs to the left stands between two characters in PDFium's order, or up to two from them. */
function besideLeft(a: PlacedChar, b: PlacedChar, all: readonly EngineChar[]): boolean {
  const last = Math.min(all.length - 1, Math.max(a.i, b.i) + 2);
  for (let k = Math.max(0, Math.min(a.i, b.i) - 2); k <= last; k++) if (runsLeft(all[k]?.ch ?? "")) return true;
  return false;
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
    // A blank the content draws between the two in its order can stand elsewhere: one before a word set to its left.
    const generated = next && all.slice(b.i + 1, a.i).some((c) => isSpace(c.ch) && isGenerated(c));
    if (generated || blankBetween(a, b, all)) return true;
    return b.from - a.to > (next ? 0.8 : SPACE_GAP_EM) * Math.max(a.c.size, b.c.size);
  }
  if (besideLeft(a, b, all) && blankBetween(a, b, all)) return true;
  // PDFium ends a line where a script leaves the baseline or the words go back to it: no space.
  const script = scriptOf(a, b) || scriptOf(b, a);
  const between = step >= 1 && step <= 3 ? all.slice(a.i + 1, b.i) : null;
  if (between !== null && !between.some((c) => isSpace(c.ch))) return b.from - a.to > 0.8 * Math.max(a.c.size, b.c.size);
  // A blank beside a letter that stands elsewhere on the line may stand there too: then the gap tells.
  if (between?.every((c) => isSpace(c.ch)) === true && !(script && between.every((c) => /^[\r\n]$/u.test(c.ch)))) return true;
  return b.from - a.to > SPACE_GAP_EM * Math.max(a.c.size, b.c.size);
}
