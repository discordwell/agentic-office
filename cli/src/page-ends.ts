// Where each drawn page of a Word file ends in the folder's text, and which of its lines draws which of the folder's. An
// end is known by the words on both of its sides: where they do not meet in the text it is not known, and nothing is
// said of it.
import type { BodyLine, PageText } from "./page-lines.ts";
import { blocksOf, bodyOf, foundWords, type Block } from "./page-words.ts";

/** The end of a drawn page: the folder lines, by index, that hold its last words and the next page's first. */
export interface PageEnd {
  readonly page: number;
  readonly last: number;
  readonly next: number;
  /** One line, a paragraph or a table's row, goes on from the page onto the next. */
  readonly within: boolean;
}

/** The pages laid on the folder's lines, page by page in the order drawn. */
export interface Placing {
  /** The end of each page but the last; null where it is not known. */
  readonly ends: readonly (PageEnd | null)[];
  /** Whether each drawn line is the body's, not a header's or footer's. */
  readonly body: readonly (readonly boolean[])[];
  /** The folder line, by index, whose words each drawn line holds; -1 where none is known. */
  readonly of: readonly (readonly number[])[];
}

/** At most this many of a block's words may be missing at a page's edge, or this share: a label, a note's number. */
const MISSING = 1;
const SHARE = 0.2;
const few = (count: number, b: Block): boolean =>
  count <= Math.max(MISSING, Math.floor(b.words.length * SHARE));

/** The places of each block's words found on each page. */
type OnPage = ReadonlyMap<number, readonly number[]>;

/** Whether the block is drawn to its last word on the page that ends with it, or from its first on the one it opens. */
function whole(places: readonly number[], b: Block, side: "end" | "start"): boolean {
  if (b.row) return few(b.words.length - places.length, b);
  return few(side === "end" ? b.words.length - 1 - Math.max(...places) : Math.min(...places), b);
}

/** The end between two pages, `on` and `then` what each holds; null where it is not known. */
function endOf(
  page: number,
  on: OnPage,
  then: OnPage,
  blocks: readonly Block[],
  drawn: readonly number[],
): PageEnd | null {
  const last = Math.max(-1, ...on.keys());
  const next = Math.min(Infinity, ...then.keys());
  const [a, b] = [blocks[last], blocks[next]];
  if (next < last || a === undefined || b === undefined) return null;
  const end = { page, last: a.at, next: b.at };
  if (last === next) return few(a.words.length - (drawn[last] ?? 0), a) ? { ...end, within: true } : null;
  if (!whole(on.get(last) ?? [], a, "end") || !whole(then.get(next) ?? [], b, "start")) return null;
  // What stands between with words or a picture may be on either page.
  if (blocks.slice(last + 1, next).some((x) => x.words.length > 0 || x.object)) return null;
  return { ...end, within: false };
}

/** The pages laid on the folder's lines. `margins`: the words of the file's headers and footers, a line each. */
export function placed(
  pages: readonly PageText[],
  lines: readonly BodyLine[],
  margins: readonly string[],
): Placing {
  const blocks = blocksOf(lines);
  const body = bodyOf(pages, margins);
  const on = pages.map(() => new Map<number, number[]>());
  const of = pages.map((p) => p.lines.map(() => -1));
  const drawn = blocks.map(() => 0);
  for (const w of foundWords(pages, body, lines, blocks)) {
    const places = on[w.page]?.get(w.block);
    if (places === undefined) on[w.page]?.set(w.block, [w.at]);
    else places.push(w.at);
    drawn[w.block] = (drawn[w.block] ?? 0) + 1;
    const own = of[w.page];
    if (own !== undefined && own[w.line] === -1) own[w.line] = blocks[w.block]?.at ?? -1;
  }
  const none: OnPage = new Map();
  const ends = pages
    .slice(0, -1)
    .map((p, k) => endOf(p.page, on[k] ?? none, on[k + 1] ?? none, blocks, drawn));
  return { ends, body, of };
}
