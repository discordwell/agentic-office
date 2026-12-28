// The words a drawn page holds, each found in the folder's text: the two run side by side in one order, so a word that
// stands in many lines is known by the words round it. A header's and footer's lines are told from the body's by the
// words header-footer.md gives them and the place they have on most pages.
import { fromEdge, norm, type BodyLine, type PageText } from "./page-lines.ts";

/** An {anchor}'s line with its {anchor}+ lines, `at` the first's index: the words a page draws of it. */
export interface Block {
  readonly at: number;
  readonly words: readonly string[];
  readonly row: boolean;
  /** It holds a picture or another object, which a page draws and no word tells the place of. */
  readonly object: boolean;
}

export function blocksOf(lines: readonly BodyLine[]): Block[] {
  const out: { at: number; words: string[]; row: boolean; object: boolean }[] = [];
  lines.forEach((l, at) => {
    const same = at > 0 && lines[at - 1]?.anchor === l.anchor ? out.at(-1) : undefined;
    const b = same ?? { at, words: [], row: l.row !== undefined, object: false };
    b.words.push(...l.draws.words);
    b.object ||= l.draws.object === true;
    if (same === undefined) out.push(b);
  });
  return out;
}

/** A word drawn: its page and its line there, by index. */
interface Drawn {
  readonly word: string;
  readonly page: number;
  readonly line: number;
  /** In a table's first row where a page that goes on with the table may repeat it. */
  readonly head: boolean;
}
/** A word of the folder's text: its block's index. */
interface Said {
  readonly word: string;
  readonly block: number;
}

const wordsIn = (text: string): string[] => norm(text).split(" ").filter((w) => w !== "");
/** Each line's words of a page, worked out once: its edges, its body and what it draws are each told by them. */
const ON_PAGE = new WeakMap<PageText, readonly (readonly string[])[]>();
function wordsOn(p: PageText): readonly (readonly string[])[] {
  const words = ON_PAGE.get(p) ?? p.lines.map(wordsIn);
  ON_PAGE.set(p, words);
  return words;
}

/** A header's or footer's words, each number one sign: a page number differs from page to page. */
const shapeOf = (words: readonly string[]): string =>
  ` ${words.map((w) => (PAGE_NUMBER.test(w) ? "#" : w)).join(" ")} `;
/** A number as a page's is written: digits, or roman. */
const PAGE_NUMBER = /^(?:\d+|[ivxlc]+)$/u;

/** A line of a page, by its place among the page's, and its words as `shapeOf` gives them. */
interface Found {
  readonly page: number;
  readonly line: number;
  /** Its foot as a share of the page's height, and how far that is from the nearer edge (`fromEdge`). */
  readonly foot: number;
  readonly off: number;
  readonly shape: string;
}
/** One that may be a header's or footer's: `margin`, by index; -1 where the page draws each of their words already. */
interface Edge extends Found {
  readonly margin: number;
}

/** The headers and footers that a page's lines draw. Each draws its words once a page: longer lines come first, and of two alike the outer one. */
function drawnBy(found: readonly Found[], margins: readonly string[]): Edge[] {
  const left = [...margins];
  return found
    .toSorted((a, b) => b.shape.length - a.shape.length || Math.abs(a.off) - Math.abs(b.off))
    .map((f) => {
      const whole = left.indexOf(f.shape);
      const margin = whole < 0 ? left.findIndex((m) => m.includes(f.shape)) : whole;
      if (margin >= 0) left[margin] = (left[margin] ?? "").replace(f.shape, " ");
      return { ...f, margin };
    });
}

/** Each page's first and last lines down the page, as long as they are words of a header or footer (`margins`). */
function edgesOf(pages: readonly PageText[], margins: readonly string[]): Edge[] {
  return pages.flatMap((p, page) => {
    const all = wordsOn(p)
      .map((words, line): Found => {
        const foot = p.feet?.[line] ?? line / p.lines.length;
        return { page, line, foot, off: fromEdge(p, foot), shape: shapeOf(words) };
      })
      .filter((f) => f.shape.trim() !== "")
      .sort((a, b) => a.foot - b.foot);
    const isBody = (f: Found): boolean => !margins.some((m) => m.includes(f.shape));
    const from = all.findIndex(isBody);
    return drawnBy(from < 0 ? all : [...all.slice(0, from), ...all.slice(all.findLastIndex(isBody) + 1)], margins);
  });
}

/** A header's or footer's line stands as far from the page's edge on every page, give or take this many points. */
const SAME_PLACE = 10;

/**
 * Which lines of each page are its body's. A line at the page's edge with a header's or footer's words is that one's
 * only where most pages have it, or another has the same line there: a title that a header repeats stands lower than
 * the header does. `margins`: the words of the file's headers and footers, a line each.
 */
export function bodyOf(pages: readonly PageText[], margins: readonly string[]): boolean[][] {
  const edges = edgesOf(pages, [...new Set(margins.map((m) => shapeOf(wordsIn(m))))]).filter((e) => e.margin >= 0);
  const isThere = (a: Edge, b: Edge): boolean => Math.abs(a.off - b.off) <= SAME_PLACE;
  const near = (e: Edge): number => edges.filter((x) => x.margin === e.margin && isThere(x, e)).length;
  const place = new Map<number, Edge>();
  for (const e of edges) {
    const had = place.get(e.margin);
    const more = had === undefined ? 1 : near(e) - near(had);
    if (had === undefined || more > 0 || (more === 0 && Math.abs(e.off) < Math.abs(had.off))) place.set(e.margin, e);
  }
  const body = pages.map((p) => wordsOn(p).map((words) => words.length > 0));
  for (const e of edges) {
    const at = place.get(e.margin);
    // A second line of one: not a number, as those of a list stand anywhere.
    const goesOn = /\p{L}/u.test(e.shape) && edges.some((x) => x.page !== e.page && x.shape === e.shape && isThere(x, e));
    const isIts = goesOn || (at !== undefined && isThere(at, e));
    const own = body[e.page];
    if (isIts && own !== undefined) own[e.line] = false;
  }
  return body;
}

/** The body's words of the pages in the order drawn. */
function drawnWords(
  pages: readonly PageText[],
  body: readonly (readonly boolean[])[],
  lines: readonly BodyLine[],
): Drawn[] {
  const heads = new Set(
    lines.flatMap((l, i) =>
      l.row?.repeats === true && lines[i - 1]?.anchor === l.row.table ? [l.draws.words.join("")] : [],
    ),
  );
  return pages.flatMap((p, page) => {
    const own = wordsOn(p).flatMap((words, line) => (body[page]?.[line] === true ? [{ line, words }] : []));
    const head = page === 0 ? 0 : headLines(own.map((o) => o.words), heads);
    return own.flatMap((o, k) =>
      o.words.map((word) => ({ word, page, line: o.line, head: k < head })),
    );
  });
}

/** The most lines a header row is looked for in at a page's top. */
const HEAD_LINES = 40;

/** How many of a page's first lines are together one of these rows. */
function headLines(words: readonly (readonly string[])[], heads: ReadonlySet<string>): number {
  let text = "";
  for (const [k, ws] of words.slice(0, HEAD_LINES).entries()) {
    text += ws.join("");
    if (heads.has(text)) return k + 1;
  }
  return 0;
}

/** Words this many together are looked for where the two texts part. */
const TOGETHER = 3;
/** The most drawn words passed over at one place: a table of contents, a page's notes, a text box. */
const PASSED = 5000;

const keyAt = (words: readonly { readonly word: string }[], i: number): string =>
  Array.from({ length: TOGETHER }, (_, k) => words[i + k]?.word ?? "").join(" ");

/** The first place from `from` on where the text goes on with TOGETHER words, by those words. */
function placesOf(text: readonly Said[]): (key: string, from: number) => number {
  const places = new Map<string, number[]>();
  text.forEach((_, j) => {
    const key = keyAt(text, j);
    const at = places.get(key);
    if (at === undefined) places.set(key, [j]);
    else at.push(j);
  });
  return (key, from) => {
    const at = places.get(key) ?? [];
    let [lo, hi] = [0, at.length];
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if ((at[mid] ?? 0) < from) lo = mid + 1;
      else hi = mid;
    }
    return at[lo] ?? -1;
  };
}

/** For each drawn word, the index of the folder word it is, or -1. Both run forward only. */
function matched(drawn: readonly Drawn[], text: readonly Said[]): Int32Array {
  // Made where the two part first: most of a file's words are drawn as they stand in the folder.
  let next: ReturnType<typeof placesOf> | null = null;
  const out = new Int32Array(drawn.length).fill(-1);
  for (let i = 0, j = 0; i < drawn.length && j < text.length; ) {
    if (drawn[i]?.word === text[j]?.word) {
      out[i++] = j++;
      continue;
    }
    // The nearest place where both go on together, by the words passed over on either side.
    next ??= placesOf(text);
    let best: { i: number; j: number; cost: number } | null = null;
    for (let a = 0; a < Math.min(PASSED, best?.cost ?? PASSED) && i + a < drawn.length; a++) {
      const to = next(keyAt(drawn, i + a), j);
      if (to >= 0 && a + to - j < (best?.cost ?? Infinity)) best = { i: i + a, j: to, cost: a + to - j };
    }
    if (best === null) break;
    ({ i, j } = best);
  }
  return out;
}

/** A row's cells are drawn side by side, so its words found out of order are its own too: between two found ones. */
function rowWords(
  found: Int32Array,
  drawn: readonly Drawn[],
  text: readonly Said[],
  blocks: readonly Block[],
): void {
  if (!found.includes(-1)) return;
  const taken = new Set(found);
  const free = new Map<number, number[]>();
  text.forEach((w, j) => {
    if (taken.has(j) || blocks[w.block]?.row !== true) return;
    const own = free.get(w.block);
    if (own === undefined) free.set(w.block, [j]);
    else own.push(j);
  });
  let before = 0;
  for (let i = 0; i < found.length; i++) {
    if ((found[i] ?? -1) >= 0) {
      before = text[found[i] ?? 0]?.block ?? before;
      continue;
    }
    let k = i;
    while (k < found.length && (found[k] ?? -1) < 0) k++;
    const after = k < found.length ? (text[found[k] ?? 0]?.block ?? before) : before;
    for (; i < k; i++)
      for (let b = before; b <= after && drawn[i]?.head === false; b++) {
        const own = free.get(b) ?? [];
        const at = own.findIndex((j) => text[j]?.word === drawn[i]?.word);
        if (at < 0) continue;
        found[i] = own.splice(at, 1)[0] ?? -1;
        break;
      }
    i--;
  }
}

/** A drawn word found in the folder's text: `at` is its place among its block's words. */
export interface FoundWord {
  readonly page: number;
  readonly line: number;
  readonly block: number;
  readonly at: number;
}

/** The body's drawn words that stand in the folder's text, in the order drawn. */
export function foundWords(
  pages: readonly PageText[],
  body: readonly (readonly boolean[])[],
  lines: readonly BodyLine[],
  blocks: readonly Block[],
): FoundWord[] {
  const text = blocks.flatMap((b, block) => b.words.map((word) => ({ word, block })));
  const from: number[] = [];
  let n = 0;
  for (const b of blocks) {
    from.push(n);
    n += b.words.length;
  }
  const drawn = drawnWords(pages, body, lines);
  const found = matched(drawn, text);
  rowWords(found, drawn, text, blocks);
  return drawn.flatMap((d, i) => {
    const j = found[i] ?? -1;
    const block = text[j]?.block;
    return block === undefined
      ? []
      : [{ page: d.page, line: d.line, block, at: j - (from[block] ?? 0) }];
  });
}
