// Where a file's pages have some words, in whatever way they are drawn: whole words, in large or small letters, over a
// line's end or a page's, set letter by letter or with no blank between them, drawn twice, and also where no viewer shows
// them.
import type { Rect } from "@agentic-office/types";
import type { PageModel, TextBlock } from "../read/index.ts";
import { boxesOf } from "./boxes.ts";
import { farApart, goesOn, lettersOf, orderedOn, orderOf, saidBy, withinOne, type Char, type Letter } from "./letters.ts";
import { flat, isOrdinary, isShort, wordsOf, type How, type Place } from "./telling.ts";

/** Words on a page: a box for each line that they stand on, and how the page spells them, by the places of its characters. */
export interface Spot extends Place {
  readonly boxes: readonly Rect[];
  /** Its characters, as the page draws them. */
  readonly letters: readonly Char[];
}

/** Where the letters say the words. What begins or ends within a letter is another word. */
function hitsIn(letters: readonly Letter[], want: readonly string[], words: string): { readonly letters: readonly Letter[]; readonly how: How }[] {
  return letters.flatMap((first, at) => {
    const end = at + want.length;
    if (first.ch !== want[0] || !want.every((ch, k) => letters[at + k]?.ch === ch) || (isShort(want.join("")) && letters.slice(at + 1, end).some((l) => l.gap !== ""))) return [];
    const longer = goesOn(letters, at) || goesOn(letters, end);
    const own = letters.slice(at, end);
    return !longer && (withinOne(letters, at) || withinOne(letters, end)) ? [] : [{ letters: own, how: longer ? "longer" : isOrdinary(saidBy(own), words) ? "ordinary" : "whole" }];
  });
}

const spotOf = (chars: readonly Char[], letters: readonly Letter[]): Spot => {
  const [first, all] = [letters.map((l) => l.is[0] ?? 0), letters.flatMap((l) => l.is)];
  return { boxes: boxesOf(chars, all), letters: all.flatMap((i) => chars[i] ?? []), from: Math.min(...first), to: Math.max(...first) + 1, said: saidBy(letters) };
};

/** Each place of the words on a page; `how`: of those that a longer word has, only such as part them no more than they were asked for. */
export function wordsAt(page: PageModel, chars: readonly Char[], words: string, how: How = "whole"): Spot[] {
  const want = [...flat(words)];
  if (want.length === 0) return [];
  // Before which of its letters a word of them begins.
  const parted = new Set(wordsOf(words).map((_, k, all) => all.slice(0, k).join("").length));
  const all = orderedOn(page, chars).orders.flatMap((letters) => hitsIn(letters, want, words));
  // What is one word in one order is none that is parted in another.
  const taken = new Set(how === "ordinary" ? all.flatMap((h) => (h.how === "whole" ? h.letters.map((l) => l.is[0]) : [])) : []);
  const hits = all.filter((h) => !h.letters.some((l) => taken.has(l.is[0]))).flatMap((h) => (h.how === how && !(how === "longer" && h.letters.some((l, k) => k > 0 && l.gap === " " && !parted.has(k))) ? [h.letters] : []));
  const had = new Set<string>();
  const signs = hits.map((h) => new Set(h.flatMap((l) => l.is)));
  return hits.flatMap((hit, k) => {
    const own = signs[k] ?? new Set();
    const key = [...own].sort((a, b) => a - b).join();
    // One order may leave out an accent that the other has.
    if (had.has(key) || signs.some((o) => o.size > own.size && own.isSubsetOf(o))) return [];
    had.add(key);
    return [spotOf(chars, hit)];
  });
}

/** What stands at the head and at the foot of a page, and is no part of its text. */
const ROUND: ReadonlySet<TextBlock["kind"]> = new Set(["header", "footer", "page_number"]);
/** Notes under the text and the like. */
const BESIDE: ReadonlySet<TextBlock["kind"]> = new Set(["other", "caption", "form_area"]);
/** What may be the end of a page's text, or the beginning of it: its last block, the last that is no note, and the one before a line that stands apart from it, as a page's foot does. */
function edgesOf(page: PageModel, end: boolean): ReadonlySet<TextBlock | undefined> {
  const all = page.blocks.filter((b) => !ROUND.has(b.kind) && b.text.trim() !== "");
  const [edge, next, ...rest] = end ? all.toReversed() : all;
  if (edge === undefined || next === undefined) return new Set([edge]);
  const away = Math.max(edge.rect.top - next.rect.bottom, next.rect.top - edge.rect.bottom);
  return new Set([edge, [edge, next, ...rest].find((b) => !BESIDE.has(b.kind)), ...(edge.lines.length === 1 && away > 1.5 * (edge.rect.bottom - edge.rect.top) ? [next] : [])]);
}

/** Blocks of running text on a page that end, or begin, as the words may be parted there: a paragraph that has more to say, wherever on the page it stands. */
function openOn(page: PageModel, end: boolean, want: string): TextBlock[] {
  return page.blocks.filter((b) => {
    if (ROUND.has(b.kind) || b.kind === "table" || (end && !/[\p{L}\p{M}\p{N}\u00ad\u2010-]\s*$/u.test(b.text))) return false;
    const own = flat(b.text);
    return [...want].some((_, k) => k > 0 && (end ? own.length > k && own.endsWith(want.slice(0, k)) : own.length > want.length - k && own.startsWith(want.slice(k))));
  });
}

/** The cells of the last row of a page, or of the first: what stands far apart on one line, each with where it begins. */
function cellsOn(page: PageModel, chars: readonly Char[], end: boolean): { readonly x: number; readonly size: number; readonly of: number; readonly letters: Letter[] }[] {
  return [...edgesOf(page, end)].flatMap((b) => {
    const edge = page.lines[(end ? b?.lines.at(-1) : b?.lines[0]) ?? -1]?.rect;
    const row = edge === undefined ? [] : (b?.lines ?? []).filter((l) => { const r = page.lines[l]?.rect; return r !== undefined && Math.min(r.bottom, edge.bottom) - Math.max(r.top, edge.top) > (edge.bottom - edge.top) / 2; });
    const cells: Letter[][] = [];
    for (const l of row) {
      let last: Char | undefined;
      for (const letter of lettersOf(chars, orderOf(page.lines[l], chars), orderedOn(page, chars).twice)) {
        const c = chars[letter.is[0] ?? -1];
        if (last === undefined || (c !== undefined && farApart(last, c))) cells.push([]);
        cells.at(-1)?.push(letter);
        last = c;
      }
    }
    return cells.flatMap((letters) => { const c = chars[letters[0]?.is[0] ?? -1]; return c === undefined ? [] : [{ x: c.rect.x0, size: c.size, of: cells.length, letters }]; });
  });
}

/** Where the words begin at the end of what one page says and go on at the beginning of the next, between any two of their letters. */
export function wordsOver([page, chars]: readonly [PageModel, readonly Char[]], [next, after]: readonly [PageModel, readonly Char[]], words: string): { readonly head: Spot; readonly tail: Spot }[] {
  const want = [...flat(words)];
  // As its lines are laid out, and as PDFium reads its characters: a line that runs to the left is laid out from its end.
  const texts = (p: PageModel, of: readonly Char[], b: TextBlock | undefined): Letter[][] => {
    const laid = b?.lines.flatMap((l) => orderOf(p.lines[l], of)) ?? [];
    const own = new Set(laid.filter((i) => i !== null));
    const all = [...of.keys()].slice(Math.min(...own), Math.max(-1, ...own) + 1).filter((i) => own.has(i) || of[i]?.ch.trim() === "");
    const { twice, raised } = orderedOn(p, of);
    return own.size === 0 ? [] : [laid, all].flatMap((order) => [order, ...(raised.size === 0 ? [] : [order.filter((i) => i === null || !raised.has(i))])]).map((order) => lettersOf(of, order, twice));
  };
  const [ends, begins] = [edgesOf(page, true), edgesOf(next, false)];
  const [open, goesOnIn] = [openOn(page, true, want.join("")), openOn(next, false, want.join(""))];
  // What is at the edge of neither page is told by both being running text.
  const isWide = open.length > 0 && goesOnIn.length > 0;
  const heads = [...ends.union(new Set(isWide ? open : []))].flatMap((b) => texts(page, chars, b));
  const tails = [...begins.union(new Set(isWide ? goesOnIn : []))].flatMap((b) => texts(next, after, b));
  // A row of a table that goes on over the page's end does so cell by cell.
  const [above, below] = [cellsOn(page, chars, true), cellsOn(next, after, false)];
  const inCells = above.flatMap((a) => below.flatMap((b) => (a.of + b.of > 2 && Math.abs(a.x - b.x) < Math.max(a.size, b.size) ? [[a.letters, b.letters] as const] : [])));
  return [...heads.flatMap((h) => tails.map((t) => [h, t] as const)), ...inCells].flatMap(([h, t]) => want.flatMap((_, k) => {
    const [head, tail] = [h.slice(h.length - k), t.slice(0, want.length - k)];
    if (k === 0 || h.length < k || [...head, ...tail].map((l) => l.ch).join("") !== want.join("") || goesOn(h, h.length - k) || withinOne(h, h.length - k) || goesOn(t, tail.length) || withinOne(t, tail.length)) return [];
    return [{ head: spotOf(chars, head), tail: spotOf(after, tail) }];
  }));
}
