// The blanks PDFium generates inside a word, found so that a page's characters leave without them. PDFium takes a page of
// short lines for one written downwards and ends a line after nearly every letter that is placed on its own, as Chrome
// places each; and it takes letters set apart, as a heading's often are, for words. A word ends where the page draws a
// blank, or where the gap is wider than the gaps between the letters of its line, by the widths of the font.

/** A character as the text page gives it, in user space. */
export interface Glyph {
  readonly ch: string;
  readonly generated: boolean;
  /** Its size as drawn, in points. */
  readonly size: number;
  readonly at: readonly [number, number];
  /** The direction its line runs in, a unit long. */
  readonly along: readonly [number, number];
  /** The font's own width of the character, in points; 0 where it has none. */
  readonly width: number;
  /** The length of its glyph's box, never less than the font's width of the glyph; 0 where it is not read. */
  readonly box: number;
}

/** Two neighbours on one line: the gap between them in ems, and what PDFium generated in it, by index. */
interface Pair {
  readonly gap: number;
  readonly generated: readonly number[];
  /** Whether the page draws a blank between them. */
  readonly drawn: boolean;
  /** Letters and figures on both sides: a leader's dots say nothing of how far apart a line's letters are set. */
  readonly letters: boolean;
}

/** A gap this much wider than the line's own between letters ends a word; PDFium's own is 0.11 to 0.14. */
const WORD_GAP = 0.1;
/** Letters set further apart than this read as words of one letter: a word gap can be as narrow. */
const SET_APART = 0.2;
/** The same on a page that draws its blanks, whose words need no gap to part them. */
const SET_APART_DRAWN = 0.35;
/** Fewer gaps between letters than this do not say how far apart a word's letters are set. */
const ENOUGH = 3;
/** Two letters no further apart than this touch as in a word: where more than one pair in eight does, none is set apart. */
const TOUCH = 0.04;
/** A wider gap starts another line, or another column's. */
const LINE_GAP = 1;
/** Neighbours whose baselines differ by more, in ems, are a word and its raised or lowered mark, or two lines. */
const ONE_BASELINE = 0.1;

const isLetter = (ch: string): boolean => /[\p{L}\p{N}]/u.test(ch);
const isBlank = (g: Glyph): boolean => g.ch.trim() === "";

/** Whether both characters are of one glyph, as "fi" can be: they stand at one place. */
const ofOneGlyph = (a: Glyph | null, b: Glyph): boolean =>
  a !== null && Math.abs(a.at[0] - b.at[0]) < 0.01 && Math.abs(a.at[1] - b.at[1]) < 0.01;

/** How far the font moves on after `g`: its width, or its glyph's where that is of several characters; 0 where neither is known. */
function advance(g: Glyph, shared: boolean): number {
  if (shared || g.width <= 0) return g.box;
  return g.box > 0 ? Math.min(g.width, g.box) : g.width;
}

/**
 * The gap from `a` to `b` in ems, by the font's widths; null where they do not stand one after another on a line.
 * `shared`: `a` is the last of several characters of one glyph.
 */
function gapOf(a: Glyph, b: Glyph, shared: boolean): number | null {
  const em = Math.max(a.size, b.size);
  const [ux, uy] = a.along;
  const on = advance(a, shared);
  if (on <= 0 || em <= 0 || ux * b.along[0] + uy * b.along[1] < 0.999) return null;
  const [dx, dy] = [b.at[0] - a.at[0], b.at[1] - a.at[1]];
  const far = dx * ux + dy * uy;
  if (far <= 0 || Math.abs(dy * ux - dx * uy) > ONE_BASELINE * em) return null;
  const gap = (far - on) / em;
  return gap > LINE_GAP ? null : gap;
}

/** The characters' lines, each the pairs of neighbours it is made of. */
function linesOf(glyphs: readonly Glyph[]): Pair[][] {
  const lines: Pair[][] = [[]];
  let last: Glyph | null = null;
  let shared = false;
  let between: number[] = [];
  glyphs.forEach((g, i) => {
    if (g.generated || isBlank(g)) {
      between.push(i);
      return;
    }
    if (ofOneGlyph(last, g)) {
      [last, shared, between] = [g, true, []];
      return;
    }
    const gap = last === null ? null : gapOf(last, g, shared);
    if (last === null || gap === null) lines.push([]);
    else
      lines.at(-1)?.push({
        gap,
        generated: between.filter((k) => glyphs[k]?.generated === true),
        drawn: between.some((k) => glyphs[k]?.generated === false),
        letters: isLetter(last.ch) && isLetter(g.ch),
      });
    [last, shared, between] = [g, false, []];
  });
  return lines;
}

/** How far apart letters are set, by the middle one of their gaps; null for too few, 0 for words of letters set close. */
function setApart(pairs: readonly Pair[], most: number): number | null {
  const gaps = pairs.flatMap((p) => (p.letters && !p.drawn ? [p.gap] : [])).sort((a, b) => a - b);
  if (gaps.length < ENOUGH) return null;
  const touching = gaps.filter((g) => g <= TOUCH).length;
  const middle = gaps[Math.floor((gaps.length - 1) / 2)] ?? 0;
  return touching * 8 > gaps.length || middle > most ? 0 : middle;
}

/** A line cut after each blank the page draws. */
function piecesOf(line: readonly Pair[]): Pair[][] {
  const out: Pair[][] = [[]];
  for (const p of line) {
    if (p.drawn) out.push([]);
    else out.at(-1)?.push(p);
  }
  return out;
}

/** Whether PDFium generated a character between two neighbours on one line: on most pages it did so at lines' ends alone. */
function anyOnLine(glyphs: readonly Glyph[]): boolean {
  let last: Glyph | null = null;
  let [shared, generated] = [false, false];
  for (const g of glyphs) {
    if (g.generated) generated = true;
    if (g.generated || isBlank(g)) continue;
    const one = ofOneGlyph(last, g);
    if (!one && generated && last !== null && gapOf(last, g, shared) !== null) return true;
    [last, shared, generated] = [g, one, false];
  }
  return false;
}

/** The characters PDFium generated inside a word, by index. */
export function blanksInWords(glyphs: readonly Glyph[]): Set<number> {
  if (!anyOnLine(glyphs)) return new Set();
  const most = glyphs.some((g) => !g.generated && isBlank(g)) ? SET_APART_DRAWN : SET_APART;
  const lines = linesOf(glyphs);
  // A line too short to say how far apart its letters are set is set as the page's others are.
  const told = lines.flatMap((line) => setApart(line, most) ?? []).sort((a, b) => a - b);
  const ofPage = told[Math.floor((told.length - 1) / 2)] ?? 0;
  return new Set(
    lines.flatMap((line) => {
      if (line.every((p) => p.generated.length === 0)) return [];
      const ofLine = setApart(line, most) ?? ofPage;
      return piecesOf(line).flatMap((piece) => {
        const apart = setApart(piece, most) ?? ofLine;
        return piece.flatMap((p) => (p.gap <= apart + WORD_GAP ? p.generated : []));
      });
    }),
  );
}
