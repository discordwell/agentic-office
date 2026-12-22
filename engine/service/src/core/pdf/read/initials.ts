// A paragraph's first letter set two lines high or more, its text beginning beside its top and going on beside its foot:
// it stands on the baseline of a later line, but is the first letter of the first. It is read there, in its size.
import type { EngineChar, PlacedChar } from "./lines.ts";
import { isGenerated, isSpace } from "./spaces.ts";

/** An initial is at least this many times its text's size. */
const LARGE = 1.8;
/** How high a capital stands, in its size. */
const CAPITAL = 0.72;
/** Its text begins this close to it, and its top and foot stand this near those of its lines, in the text's size. */
const CLOSE = 1.2;
const LEVEL = 0.4;
/** The text may stand this far into the box of a letter that is narrow where the text is, as an A is at its top. */
const OVER = 0.5;

const LETTER = /^[\p{L}\p{M}]$/u;
/** The letters that are a word of their own. */
const WORD = /^[AIO]$/u;

/** The leftmost character of `text`, what stands right of `p`, close to it on a baseline that `on` takes. */
function besideIt(p: PlacedChar, text: readonly PlacedChar[], on: (q: PlacedChar) => boolean): PlacedChar | undefined {
  return text
    .filter((q) => q.from - p.to <= CLOSE * q.c.size && on(q))
    .sort((a, b) => a.from - b.from)[0];
}

/** The word that starts at `q`, as the file draws its letters one after another. */
function wordAt(q: PlacedChar, all: readonly EngineChar[]): string {
  let word = "";
  for (let k = q.i; LETTER.test(all[k]?.ch ?? ""); k++) word += all[k]?.ch ?? "";
  return word;
}

/** The first letter of the text `p` is the initial of; null where it is none. */
function textOf(p: PlacedChar, placed: readonly PlacedChar[], all: readonly EngineChar[]): PlacedChar | null {
  const near = placed.filter((q) => q !== p && q.dir === 0 && !q.invisible && q.from >= p.to - OVER * q.c.size && q.from - p.to <= p.c.size);
  // A word or a line set as large as the letter is no text it begins.
  if (near.some((q) => LARGE * q.c.size > p.c.size && Math.abs(q.base - p.base) <= p.c.size)) return null;
  const first = besideIt(p, near, (q) => Math.abs(q.base - CAPITAL * q.c.size - p.c.rect.top) <= LEVEL * q.c.size);
  if (first === undefined) return null;
  const foot = besideIt(p, near, (q) => q.base > first.base + 0.5 * q.c.size && Math.abs(q.base - p.base) <= LEVEL * q.c.size);
  // A letter that heads the lines beside it, as a word list's does, has a word of its own after it.
  return foot !== undefined && /^(?:\p{Ll}|\p{Lu}+$)/u.test(wordAt(first, all)) ? first : null;
}

/**
 * Whether the initial is a word: the file draws a blank after it, or, as a browser draws none there, what follows is a
 * word of the page by itself ("A" before "boat") and not with it.
 */
function isWord(p: PlacedChar, first: PlacedChar, all: readonly EngineChar[], words: () => ReadonlySet<string>): boolean {
  const blank = [all[p.i + 1], all[first.i - 1]].some(
    (c) => c !== undefined && isSpace(c.ch) && !isGenerated(c) && c.rect.x0 >= p.to - 1 && c.rect.x1 <= first.from + 1,
  );
  const rest = wordAt(first, all).toLowerCase();
  return blank || (WORD.test(p.c.ch) && words().has(rest) && !words().has(p.c.ch.toLowerCase() + rest));
}

/** A page's words in small letters, those that stand by themselves in the file's order. */
function wordsOf(all: readonly EngineChar[]): ReadonlySet<string> {
  const text = all.map((c) => c.ch).join("").toLowerCase();
  return new Set(text.match(/(?<=\s)\p{L}+/gu));
}

/** A page's characters, each such letter set at the head of its first line, as high as the letters after it. */
export function withInitials(placed: readonly PlacedChar[], all: readonly EngineChar[]): PlacedChar[] {
  const sizes = placed.map((p) => p.c.size).sort((a, b) => a - b);
  const usual = sizes[Math.floor(sizes.length / 2)] ?? 0;
  let known: ReadonlySet<string> | null = null;
  const words = (): ReadonlySet<string> => (known ??= wordsOf(all));
  return placed.map((p) => {
    if (p.c.size < LARGE * usual || p.dir !== 0 || p.invisible || !/^\p{Lu}$/u.test(p.c.ch)) return p;
    const first = textOf(p, placed, all);
    if (first === null) return p;
    const { size } = first.c;
    const rect = { ...p.c.rect, top: first.base - CAPITAL * size, bottom: first.base };
    return { ...p, initial: { foot: p.base, word: isWord(p, first, all, words) }, base: first.base, c: { ...p.c, size, rect } };
  });
}
