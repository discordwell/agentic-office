// A comment or a link that begins or ends inside a change. The diff strikes a word whole, and neighbouring ones together,
// and so would take a comment on the "10" of "10%" along to the sign, and one on "monthly" to the word before it, and a
// link's end with the words of the next one. A change stops at such an edge where the letters past it stay, and is cut
// there where each old word has its new one. At a link's it is cut too where signs alone are past it, as half the brackets
// of a mark, "[Client" and "]": the new words go where the old ones stood, so that they are on one side of the edge.
import type { Named, Piece, WPara } from "../wml/index.ts";
import { tokenize, type NewRun, type Region } from "./diff.ts";
import type { Layout } from "./layout.ts";
import { isWord } from "./words.ts";

const EDGES: ReadonlySet<string> = new Set(["w:commentRangeStart", "w:commentRangeEnd"]);

/** The offsets in the text at which a comment begins or ends in the paragraph, and those at which a link does. */
interface Edges {
  readonly comments: readonly number[];
  readonly links: readonly number[];
}
function edgesIn(n: Named, para: WPara, { segments, text }: Layout): Edges {
  const [comments, links]: [number[], number[]] = [[], []];
  const shown = segments.flatMap((s) => (s.k === "gone" ? [] : [{ at: s.k === "atom" ? s.first : s.leaf.el, from: s.from }]));
  const after = (i: number): number => shown.find((s) => s.at > i)?.from ?? text.length;
  for (let i = para.at; i < (n.t.pair[para.at] ?? para.at); i++) if (EDGES.has(n.name[i] ?? "")) comments.push(after(i));
  // A link is a w:hyperlink, or a HYPERLINK field from its begin marker to its end.
  const walk = (pieces: readonly Piece[]): void => {
    for (const p of pieces) {
      if (p.k === "link") links.push(after(p.at), after(p.field?.end ?? n.t.pair[p.at] ?? p.at));
      if (p.k === "control") walk(p.children);
    }
  };
  walk(para.pieces);
  return { comments, links };
}

const same = (a: string, b: string, most: number, at: (s: string, k: number) => string | undefined): number => {
  let k = 0;
  while (k < most && at(a, k) === at(b, k)) k++;
  return k;
};

/** The part from..to of a region's new text, over the document's characters of `doc`. */
function part(r: Region, doc: { readonly from: number; readonly to: number }, from: number, to: number): Region {
  const { runs, at, ...rest } = r;
  let k = 0;
  const cut = runs?.flatMap((x): NewRun[] => {
    const [start, end] = [k, (k += x.text.length)];
    const text = x.text.slice(Math.max(from - start, 0), Math.max(to - start, 0));
    return end <= from || start >= to || text === "" ? [] : [{ ...x, text }];
  });
  return { ...rest, ...doc, text: r.text.slice(from, to), ...(at === undefined ? {} : { at: at + from }), ...(cut === undefined ? {} : { runs: cut }) };
}

const kindOf = (token: string): string => (isWord(token) ? "word" : token.trim() === "" ? "space" : "sign");

/** The region cut at a link's edge past which it has no word, or that cuts its only word in two: all new text on one side. */
function besideLink(r: Region, old: string, edge: number): Region[] {
  const words = (text: string): number => tokenize(text).filter((t) => isWord(t.text)).length;
  const [left, right] = [words(old.slice(0, edge - r.from)), words(old.slice(edge - r.from))];
  if (left > 0 && right > 0 && words(old) > 1) return [r];
  const at = left === 0 && right > 0 ? 0 : r.text.length;
  return [part(r, { from: r.from, to: edge }, 0, at), part(r, { from: edge, to: r.to }, at, r.text.length)];
}

/** The region cut at an edge between two of its tokens where the new text has a token of its kind for each: "due monthly," to "paid yearly;". */
function parted(r: Region, old: string, edge: number): Region[] {
  const [was, now] = [tokenize(old), tokenize(r.text)];
  const k = was.findIndex((t) => r.from + t.at === edge);
  const alike = was.length === now.length && was.every((t, i) => kindOf(t.text) === kindOf(now[i]?.text ?? ""));
  const at = now[k]?.at;
  if (k < 0 || !alike || at === undefined) return [r];
  return [part(r, { from: r.from, to: edge }, 0, at), part(r, { from: edge, to: r.to }, at, r.text.length)];
}

export const keptOutOfComments = (regions: readonly Region[], n: Named | undefined, para: WPara, layout: Layout): Region[] =>
  keptOutOf(regions, layout.text, n === undefined ? { comments: [], links: [] } : edgesIn(n, para, layout));

/** The regions of `text`, each stopping at the edges it runs over where the letters past them stay. */
export function keptOutOf(regions: readonly Region[], text: string, { comments, links }: Edges): Region[] {
  const edges = [...new Set([...comments, ...links])].sort((a, b) => a - b);
  if (edges.length === 0) return [...regions];
  return regions.flatMap((r) => {
    const inside = edges.filter((e) => e > r.from && e < r.to);
    if (inside.length === 0 || r.text === "") return [r];
    const old = text.slice(r.from, r.to);
    const most = Math.min(old.length, r.text.length);
    const head = same(old, r.text, most, (s, k) => s[k]);
    const tail = same(old, r.text, most - head, (s, k) => s[s.length - 1 - k]);
    // Between two words an edge is no part of either: "deposit" to "deposits" before "is" is a new word.
    const within = inside.filter((e) => /^\S\S$/u.test(text.slice(e - 1, e + 1)));
    const from = Math.max(r.from, ...within.filter((e) => e - r.from <= head));
    const to = Math.min(r.to, ...within.filter((e) => e > from && r.to - e <= tail));
    const cut = part(r, { from, to }, from - r.from, r.text.length - (r.to - to));
    return inside.reduceRight<Region[]>((out, e) => {
      const [first = cut, ...rest] = out;
      if (e <= first.from || e >= first.to) return out;
      const was = text.slice(first.from, first.to);
      const cuts = parted(first, was, e);
      return [...(cuts.length === 1 && links.includes(e) ? besideLink(first, was, e) : cuts), ...rest];
    }, [cut]);
  });
}
