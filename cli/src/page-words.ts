// The words a drawn page holds, each found in the folder's text: the two run side by side in one order, so a word that
// stands in many lines is known by the words round it. A header's and footer's lines are told from the body's by the
// words header-footer.md gives them and the place they have on most pages.
import { norm, type BodyLine, type PageText } from "./page-lines.ts";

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

/** A header's or footer's words, each number one sign: a page number differs from page to page. */
const shapeOf = (words: readonly string[]): string =>
  ` ${words.map((w) => (PAGE_NUMBER.test(w) ? "#" : w)).join(" ")} `;
/** A number as a page's is written: digits, or roman. */
const PAGE_NUMBER = /^(?:\d+|[ivxlc]+)$/u;

/** A line of a page, by its place among the page's, that may be one of a header or footer: `margin`. */
interface Edge {
  readonly page: number;
  readonly line: number;
  readonly foot: number;
  readonly margin: number;
}

/** Each page's first and last lines down the page, as long as they are words of a header or footer (`margins`). */
function edgesOf(pages: readonly PageText[], margins: readonly string[]): Edge[] {
  return pages.flatMap((p, page) => {
    const all = p.lines.map((l, line): Edge => {
      const shape = shapeOf(wordsIn(l));
      const margin = shape.trim() === "" ? -1 : margins.findIndex((m) => m.includes(shape));
      return { page, line, foot: p.feet?.[line] ?? line / p.lines.length, margin };
    });
    const down = all.filter((e) => shapeOf(wordsIn(p.lines[e.line] ?? "")).trim() !== "");
    down.sort((a, b) => a.foot - b.foot);
    const from = down.findIndex((e) => e.margin < 0);
    const to = down.findLastIndex((e) => e.margin < 0);
    return from < 0 ? down : [...down.slice(0, from), ...down.slice(to + 1)];
  });
}

/** A header's or footer's line stands at one height on every page, give or take this share of the page's. */
const SAME_PLACE = 0.012;

/**
 * Which lines of each page are its body's. A line at the page's edge with a header's or footer's words is that one's
 * only where most pages have it: a title that a header repeats stands lower than the header does. `margins`: the
 * words of the file's headers and footers, a line each.
 */
export function bodyOf(pages: readonly PageText[], margins: readonly string[]): boolean[][] {
  const edges = edgesOf(pages, margins.map((m) => shapeOf(wordsIn(m))));
  const near = (e: Edge): number =>
    edges.filter((x) => x.margin === e.margin && Math.abs(x.foot - e.foot) <= SAME_PLACE).length;
  const out = (e: Edge): number => Math.min(e.foot, 1 - e.foot);
  const place = new Map<number, Edge>();
  for (const e of edges) {
    const had = place.get(e.margin);
    const more = had === undefined ? 1 : near(e) - near(had);
    if (had === undefined || more > 0 || (more === 0 && out(e) < out(had))) place.set(e.margin, e);
  }
  const body = pages.map((p) => p.lines.map((l) => wordsIn(l).length > 0));
  for (const e of edges)
    if (Math.abs((place.get(e.margin)?.foot ?? 0) - e.foot) <= SAME_PLACE) {
      const own = body[e.page];
      if (own !== undefined) own[e.line] = false;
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
    const own = p.lines.flatMap((l, line) =>
      body[page]?.[line] === true ? [{ line, words: wordsIn(l) }] : [],
    );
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
  const next = placesOf(text);
  const out = new Int32Array(drawn.length).fill(-1);
  for (let i = 0, j = 0; i < drawn.length && j < text.length; ) {
    if (drawn[i]?.word === text[j]?.word) {
      out[i++] = j++;
      continue;
    }
    // The nearest place where both go on together, by the words passed over on either side.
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
