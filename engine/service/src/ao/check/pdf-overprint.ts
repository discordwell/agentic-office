// Words of a PDF's page printed over others, letter on letter: a script that writes the new words where the old ones
// still stand, or whose long cell runs into the next. A formula's signs, a caption's raised number and a form's large
// figure share a line's height with others and stand on none; a letter set twice a hair apart is bold, and a large pale
// word under all others is a watermark. Word draws the brace under a formula by letters of its typeface for formulas.
import type { PageModel, TextLine } from "../../core/pdf/read/index.ts";
import type { Faces } from "./pdf-put-in.ts";
import { cut, type Finding } from "./things.ts";

export interface Letter {
  readonly c: string;
  readonly x0: number;
  readonly x1: number;
  /** Its baseline, from the page's top. */
  readonly base: number;
  readonly size: number;
  readonly pale: boolean;
}

/** Baselines nearer than this share of the smaller letter's size are one height: the letters stand in one another. */
const LEVEL = 0.45;
/** The share of the narrower letter's width that two must share to stand on one another: more than a font's own kerning. */
const SHARED = 0.4;
/** A letter so many times another's size is a mark set behind the words, a pale one from fewer. */
const MARK = { any: 3, pale: 2 };

/** How many times its size the widest letter is wide: one set larger by its matrix than its font size says shows by its width. */
const WIDE = 1.2;
/** A letter or a figure, no accent set by itself over the letter it belongs to. */
const LETTER = /[\p{Lu}\p{Ll}\p{Lt}\p{Lo}\p{N}]/u;

const pale = (rgb: string): boolean => [1, 3, 5].every((i) => Number.parseInt(rgb.slice(i, i + 2), 16) >= 0xb0);

/** A typeface for formulas, as Cambria Math is. */
const FORMULAS = /math/iu;

export function lettersOf(l: TextLine, faceOf: Faces): Letter[] {
  if (l.invisible || l.aslant === true || l.dir !== 0) return [];
  return l.spans.filter((s) => !FORMULAS.test(faceOf(s.font).name)).flatMap((s) =>
    [...s.text].flatMap((c, i): Letter[] => {
      const [x0 = 0, x1 = 0] = [s.xs[2 * i], s.xs[2 * i + 1]];
      // Both letters of one sign, as Th joined, are given the room of the whole.
      if (i > 0 && x0 === s.xs[2 * i - 2] && x1 === s.xs[2 * i - 1]) return [];
      return LETTER.test(c) && x1 > x0 ? [{ c, x0, x1, base: l.base - s.rise, size: Math.max(s.size, (x1 - x0) / WIDE), pale: pale(s.color) }] : [];
    }),
  );
}

export const behind = (a: Letter, b: Letter): boolean => a.size >= MARK.any * b.size || (a.pale && a.size >= MARK.pale * b.size);
const on = (a: Letter, b: Letter, level: number = LEVEL): boolean =>
  a.c !== b.c &&
  Math.abs(a.base - b.base) < level * Math.min(a.size, b.size) &&
  Math.min(a.x1, b.x1) - Math.max(a.x0, b.x0) > SHARED * Math.min(a.x1 - a.x0, b.x1 - b.x0) &&
  !behind(a, b) &&
  !behind(b, a);

/** How many letters of one line stand on another's. */
const struck = (a: readonly Letter[], b: readonly Letter[]): number => a.filter((x) => b.some((y) => on(x, y))).length;

/** How many letters must be struck, and what share of the shorter line, for the words to be printed over others. */
const ENOUGH = { alone: 4, changed: 2, share: 0.3 };
/** The same within one line, whose reader took both for one: the letters that stand on the one before. */
const TANGLED = { alone: { least: 4, share: 0.2, level: 0.2 }, changed: { least: 2, share: 0, level: LEVEL } };
/** The same where only the ends of words on one baseline do, as a chart's labels run each into the next. */
const MET = { least: 4, share: 0.08, level: 0.05 };

/** Letters that hang over the ones beside them in an italic typeface: they tell nothing of a line that they stand in themselves. */
const HANGING = /[fjyJſ]/u;

function tangled(all: readonly Letter[], { least, share, level }: { readonly least: number; readonly share: number; readonly level: number }): boolean {
  const sorted = all.filter((l) => !HANGING.test(l.c)).toSorted((a, b) => a.x0 - b.x0);
  const n = sorted.filter((x, i) => {
    const before = sorted[i - 1];
    return before !== undefined && on(before, x, level);
  }).length;
  return n >= least && n > share * sorted.length;
}

/** Whether the letters of an old line all stand where they stood, among those of a new one. */
const stillStand = (was: readonly Letter[], now: readonly Letter[]): boolean =>
  was.every((o) => now.some((l) => l.c === o.c && Math.abs(l.x0 - o.x0) < SHARED * (o.x1 - o.x0)));

/** The lines of a page that are printed over others, each pair once; `old`: the page as it was, whose own such lines are left; `faceOf`: the new file's typefaces. */
export function overprinted(at: string, page: PageModel, old: PageModel | null, faceOf: Faces): Finding[] {
  const had = new Set((old?.lines ?? []).map((l) => l.text));
  const lines = page.lines.filter((l) => l.covered.length === 0).map((l) => ({ l, letters: lettersOf(l, faceOf), fresh: !had.has(l.text) }));
  const least = old === null ? ENOUGH.alone : ENOUGH.changed;
  const over = (a: readonly Letter[], b: readonly Letter[]): boolean => {
    const n = Math.min(struck(a, b), struck(b, a));
    return n >= least && n >= ENOUGH.share * Math.min(a.length, b.length);
  };
  const finding = (l: TextLine, seen: string): Finding => ({ key: `over ${at} ${l.text}`, at, seen, fix: "Move one of the two clear of the other, or take the old words out", rank: 1 });
  return lines.flatMap(({ l, letters, fresh }, k): Finding[] => {
    if (!fresh || letters.length === 0) return [];
    if (tangled(letters, old === null ? TANGLED.alone : TANGLED.changed)) {
      const was = old?.lines.find((o) => ((was) => over(letters, was) && stillStand(was, letters))(lettersOf(o, faceOf)));
      return [finding(l, was === undefined ? `the words of "${cut(l.text)}" are printed over one another` : `other words are printed over "${cut(was.text)}"`)];
    }
    if (old === null && tangled(letters, MET)) return [{ ...finding(l, `the words "${cut(l.text)}" run into one another`), fix: "Give each its own room: turn a chart's labels, or set them on two lines" }];
    // Of two new lines on one another, the later is told.
    const under = lines.find((o, j) => o.l !== l && (!o.fresh || j < k) && over(letters, o.letters));
    return under === undefined ? [] : [finding(l, `"${cut(l.text)}" is printed over "${cut(under.l.text)}"`)];
  });
}
