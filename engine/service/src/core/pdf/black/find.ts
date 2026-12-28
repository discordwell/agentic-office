// Where a file's pages have some words, in whatever way they are drawn: whole words, in large or small letters, over a
// line's end or a page's, set letter by letter or with no blank between them, drawn twice, and also where no viewer shows
// them.
import type { EngineDoc } from "@agentic-office/contracts";
import type { Rect } from "@agentic-office/types";
import type { PageModel, TextBlock, TextLine } from "../read/index.ts";
import { lineChars } from "../words/printed.ts";
import { flat, isOne, isOrdinary, isRunOn, isShort, wordsOf, type How, type Place } from "./telling.ts";

type Char = Awaited<ReturnType<EngineDoc["chars"]>>[number];

/** Words on a page: a box for each line that they stand on, and how the page spells them, by the places of its characters. */
export interface Spot extends Place {
  readonly boxes: readonly Rect[];
  /** Its characters, as the page draws them. */
  readonly letters: readonly Char[];
}

/** One letter of a text that is searched: what it says, as the page has it too, and the characters it is, an accent that is drawn by itself among them, and the same letter drawn there again. */
interface Letter {
  readonly ch: string;
  said: string;
  readonly is: number[];
  /** What stands between it and the one before: nothing, a line's end after a hyphen, a sign that the file gives no meaning, a blank that nobody drew and PDFium guesses, or what parts words. */
  readonly gap: "" | "-\n" | "\ufffd" | "\u200a" | " ";
}
const isJoined = (l: Letter | undefined): boolean => l !== undefined && (l.gap === "" || l.gap === "-\n");
/** A sign that may be a part of a letter, or one of its own, and is told as neither. */
const UNTOLD = /^[\0\u0001\u0003-\u0008\u000e-\u001f\ue000-\uf8ff\ufffd]$/u;

/** An accent as a sign of its own, which typesetters draw first and the letter under it after. */
const ACCENT = /^[`^~\u00a8\u00af\u00b4\u00b8\u02c6\u02c7\u02d8-\u02dd]$/u;
const standsOver = (accent: Char, letter: Char | undefined): boolean =>
  letter !== undefined && /^\p{L}/u.test(letter.ch) && Math.min(accent.rect.x1, letter.rect.x1) - Math.max(accent.rect.x0, letter.rect.x0) > (accent.rect.x1 - accent.rect.x0) / 2;

/** Letters nearer to each other than this share of their size are at one place: no letter is as narrow. */
const ONE_PLACE = 0.15;
/** Places are looked for in squares of so many points. */
const CELL = 8;
/** For each character that says again what another object has at its place, as programs draw a word twice to have it bold or to have a scan searched, the first one there. */
function drawnTwice(chars: readonly Char[]): ReadonlyMap<number, number> {
  const [out, at] = [new Map<number, number>(), new Map<number, number[]>()];
  chars.forEach((c, i) => {
    if (c.obj < 0 || c.ch.trim() === "") return;
    const by = ONE_PLACE * c.size;
    const same = (k: number): boolean => {
      const o = chars[k];
      // The characters that one glyph stands for are at one place too.
      return o !== undefined && o.ch === c.ch && (o.obj !== c.obj || i - k > 3) && Math.abs(o.origin.x - c.origin.x) < by && Math.abs(o.origin.y - c.origin.y) < by && Math.abs(o.rect.x0 - c.rect.x0) < by;
    };
    let first: number | undefined;
    const [x0, x1, y0, y1] = [c.origin.x - by, c.origin.x + by, c.origin.y - by, c.origin.y + by].map((n) => Math.floor(n / CELL)) as [number, number, number, number];
    for (let x = x0; x <= x1 && first === undefined; x++) for (let y = y0; y <= y1 && first === undefined; y++) first = at.get(x * 65536 + y)?.find(same);
    if (first !== undefined) {
      out.set(i, first);
      return;
    }
    const cell = Math.floor(c.origin.x / CELL) * 65536 + Math.floor(c.origin.y / CELL);
    const here = at.get(cell);
    if (here === undefined) at.set(cell, [i]);
    else here.push(i);
  });
  return out;
}

/** Letters of one line further apart than this many times their size, or back over what stands before them, are of two words. */
const FAR = 1;
const farApart = (a: Char, b: Char): boolean => {
  const size = Math.max(4, a.size, b.size);
  return Math.max(a.rect.x0 - b.rect.x1, b.rect.x0 - a.rect.x1, a.rect.top - b.rect.bottom, b.rect.top - a.rect.bottom) > FAR * size;
};

/** The characters in an order, as letters alone. A hyphen at a line's end parts a word that goes on; any other sign parts words. */
function lettersOf(chars: readonly Char[], order: readonly (number | null)[], twice: ReadonlyMap<number, number>): Letter[] {
  const out: Letter[] = [];
  const first = new Map<number, Letter>();
  let gap: Letter["gap"] = " ";
  let over: number[] = [];
  let last: Char | undefined;
  order.forEach((i, k) => {
    const c = i === null ? undefined : chars[i];
    // A letter that is two units of UTF-16 is given as two characters, one after the other.
    const [half, rest] = [order[k - 1], order[k + 1]];
    if (i !== null && c !== undefined && /^[\udc00-\udfff]$/.test(c.ch) && /^[\ud800-\udbff]$/.test(chars[half ?? -1]?.ch ?? "")) return;
    const again = i === null ? undefined : first.get(twice.get(i) ?? i);
    if (i !== null && again !== undefined) {
      again.is.push(i);
      return;
    }
    const pair = /^[\ud800-\udbff]$/.test(c?.ch ?? "") && rest != null ? [rest] : [];
    const text = `${c?.ch ?? ""}${pair.map((r) => chars[r]?.ch ?? "").join("")}`;
    const said = flat(text);
    if (i !== null && c !== undefined && ACCENT.test(c.ch) && standsOver(c, chars[order[k + 1] ?? -1])) {
      over.push(i);
      return;
    }
    const before = (gap === "" || gap === "-\n") && said === "" && /^[\p{M}\u0640]+$/u.test(c?.ch ?? "") ? out.at(-1) : undefined;
    if (i !== null && before !== undefined) {
      before.is.push(i);
      before.said += text;
      return;
    }
    if (i === null || c === undefined || said === "") {
      const hyphen = c !== undefined && /[-\u00ad\u0002\u2010]/u.test(c.ch) && (order[k + 1] === null || (chars[order[k + 1] ?? -1]?.ch.trim() ?? "") === "");
      const after = k > 0 ? chars[order[k - 1] ?? -1]?.ch : undefined;
      if (gap !== " " && c !== undefined && UNTOLD.test(c.ch)) {
        gap = "\ufffd";
        return;
      }
      const goes = hyphen || (after !== undefined && /[-\u00ad\u0002\u2010]/u.test(after) && (c === undefined || c.ch.trim() === ""));
      gap = (gap === "" || gap === "-\n") && goes ? "-\n" : gap !== " " && c?.ch === " " && c.obj < 0 ? "\u200a" : " ";
      return;
    }
    if (gap === "" && last !== undefined && farApart(last, c)) gap = " ";
    last = c;
    for (const [n, ch] of [...said].entries()) {
      const letter: Letter = { ch, said: n === 0 ? `${text}${over.map((o) => chars[o]?.ch ?? "").join("")}` : "", is: [i, ...pair, ...over], gap };
      out.push(letter);
      if (n === 0) for (const x of [i, ...pair]) first.set(twice.get(x) ?? x, letter);
      [gap, over] = ["", []];
    }
  });
  return out;
}

/** Whether a letter goes on with the one before it, as one word. A figure after a name, as a footnote's, is no part of it, nor is a letter after a number. */
const goesOn = (letters: readonly Letter[], k: number): boolean =>
  isJoined(letters[k]) && !isRunOn(letters[k - 1]?.ch) && !isRunOn(letters[k]?.ch) && /\p{N}/u.test(letters[k - 1]?.ch ?? "") === /\p{N}/u.test(letters[k]?.ch ?? "");
/** Whether a place between two letters is within one of them. */
const withinOne = (letters: readonly Letter[], k: number): boolean => isJoined(letters[k]) && isOne(letters[k - 1]?.ch, letters[k]?.ch);
const saidBy = (letters: readonly Letter[]): string => letters.map((l, k) => `${k === 0 || l.gap === "\ufffd" ? "" : l.gap}${l.said}`).join("");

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

const area = (r: Rect): number => Math.max(0, r.x1 - r.x0) * Math.max(0, r.bottom - r.top);
const around = (a: Rect, b: Rect): Rect => ({ x0: Math.min(a.x0, b.x0), top: Math.min(a.top, b.top), x1: Math.max(a.x1, b.x1), bottom: Math.max(a.bottom, b.bottom) });

/** Whether a letter leans, by more than a page that was laid askew on a scanner. */
const leans = ({ angle }: Char): boolean => Math.abs((((angle % 90) + 90) % 90) - 45) < 40;
/** How far under its line and over it a letter reaches, of its size. */
const [FOOT, HEAD] = [0.2, 0.75];

/** Boxes that make up the slanted strip some letters of one line stand in: none of them reaches over a letter beside it. `next`: the character after them. */
function stripOf(line: readonly Char[], next: Char | undefined): Rect[] {
  const [first, last] = [line[0], line.at(-1)];
  if (first === undefined || last === undefined) return [];
  const middle = (c: Char): { x: number; y: number } => ({ x: (c.rect.x0 + c.rect.x1) / 2, y: (c.rect.top + c.rect.bottom) / 2 });
  const long = Math.hypot(last.origin.x - first.origin.x, last.origin.y - first.origin.y);
  if (long < 0.01) return line.map((c) => c.rect);
  const [ux, uy] = [(last.origin.x - first.origin.x) / long, (last.origin.y - first.origin.y) / long];
  // A letter ends as far behind its middle as it begins before it.
  const own = long + 2 * ((middle(last).x - last.origin.x) * ux + (middle(last).y - last.origin.y) * uy);
  const [dx, dy] = [(next?.origin.x ?? 0) - first.origin.x, (next?.origin.y ?? 0) - first.origin.y];
  const [on, off] = [dx * ux + dy * uy, dx * uy - dy * ux];
  const end = next !== undefined && on > long + 0.01 && Math.abs(off) < 0.1 * last.size ? Math.min(own, on) : own;
  const size = Math.max(...line.map((c) => c.size));
  const at = (along: number, up: number): { x: number; y: number } => ({ x: first.origin.x + along * ux + up * size * uy, y: first.origin.y + along * uy - up * size * ux });
  const corners = [at(0, -FOOT), at(end, -FOOT), at(end, HEAD), at(0, HEAD)];
  const [top, bottom] = [Math.min(...corners.map((p) => p.y)), Math.max(...corners.map((p) => p.y))];
  const count = Math.min(200, Math.ceil(bottom - top));
  return Array.from({ length: count }, (_, k) => k).flatMap((k): Rect[] => {
    const [from, to] = [k, k + 1].map((n) => top + (n * (bottom - top)) / count) as [number, number];
    const y = (from + to) / 2;
    const xs = corners.flatMap((p, i) => { const q = corners[(i + 1) % 4] ?? p; return (p.y <= y) === (q.y <= y) ? [] : [p.x + ((y - p.y) / (q.y - p.y)) * (q.x - p.x)]; });
    // Each reaches a little over the next, so that nothing shines through between them.
    return xs.length < 2 ? [] : [{ x0: Math.min(...xs), x1: Math.max(...xs), top: from, bottom: to + 0.02 }];
  });
}

/** The boxes round letters, one for those of a line; where the line is slanted, as many as follow it. */
function boxesOf(chars: readonly Char[], hit: readonly number[]): Rect[] {
  const out: { box: Rect; ink: number }[] = [];
  const slanted: { readonly line: Char[]; next: Char | undefined }[] = [];
  for (const i of new Set(hit)) {
    const c = chars[i];
    if (c === undefined) continue;
    if (leans(c)) {
      const [strip, before] = [slanted.at(-1), slanted.at(-1)?.line.at(-1)];
      if (strip !== undefined && before !== undefined && before.angle === c.angle && !farApart(before, c)) [strip.next] = [chars[i + 1], strip.line.push(c)];
      else slanted.push({ line: [c], next: chars[i + 1] });
      continue;
    }
    const last = out.at(-1);
    const size = Math.max(4, c.size);
    const box = last === undefined ? c.rect : around(last.box, c.rect);
    const near = last !== undefined && area(box) <= 2.5 * (last.ink + area(c.rect)) && Math.min(Math.max(c.rect.x0 - last.box.x1, last.box.x0 - c.rect.x1), Math.max(c.rect.top - last.box.bottom, last.box.top - c.rect.bottom)) < size;
    if (last !== undefined && near) out[out.length - 1] = { box, ink: last.ink + area(c.rect) };
    else out.push({ box: c.rect, ink: area(c.rect) });
  }
  return [...out.map((o) => o.box), ...slanted.flatMap((x) => stripOf(x.line, x.next))];
}

/** What a line prints, by its characters, a blank of its text between its words and at its end. */
function orderOf(line: TextLine | undefined, chars: readonly Char[]): (number | null)[] {
  const own = line === undefined ? null : lineChars(line, chars);
  if (line === undefined || own === null) return [];
  const out: (number | null)[] = [];
  let k = 0;
  for (const word of line.text.split(/\s+/u)) {
    for (let n = 0; n < word.length && k < own.length;) {
      const i = own[k++] ?? 0;
      out.push(i);
      n += chars[i]?.ch.length ?? 1;
    }
    out.push(null);
  }
  return out;
}

const spotOf = (chars: readonly Char[], letters: readonly Letter[]): Spot => {
  const [first, all] = [letters.map((l) => l.is[0] ?? 0), letters.flatMap((l) => l.is)];
  return { boxes: boxesOf(chars, all), letters: all.flatMap((i) => chars[i] ?? []), from: Math.min(...first), to: Math.max(...first) + 1, said: saidBy(letters) };
};

/** The figures that a page has small beside its letters, as a note's number is: they part no name. */
function raisedOn(chars: readonly Char[]): ReadonlySet<number> {
  const out = new Set<number>();
  const letters = [...chars.keys()].filter((i) => /[\p{L}\p{N}]/u.test(chars[i]?.ch ?? ""));
  letters.forEach((i, k) => {
    const [c, a, b] = [chars[i], chars[letters[k - 1] ?? -1], chars[letters[k + 1] ?? -1]];
    if (c === undefined || !/\p{N}/u.test(c.ch)) return;
    const small = (o: Char | undefined): boolean => o !== undefined && (c.size < 0.8 * o.size || (/\p{No}/u.test(c.ch) && /\p{L}/u.test(o.ch)));
    // A number of several figures is one.
    if (small(a) || small(b) || (out.has(letters[k - 1] ?? -1) && a?.size === c.size)) out.add(i);
  });
  return out;
}

/** A page's letters as they are searched: in the order that PDFium reads its characters in, those that are seen alone too where others lie under them, and in the order of its lines, each also without the numbers of notes. */
interface Ordered {
  readonly twice: ReadonlyMap<number, number>;
  readonly raised: ReadonlySet<number>;
  readonly orders: readonly (readonly Letter[])[];
}
const ordered = new WeakMap<readonly Char[], Ordered>();
function orderedOn(page: PageModel, chars: readonly Char[]): Ordered {
  const had = ordered.get(chars);
  if (had !== undefined) return had;
  const lines = new Set([...page.blocks.flatMap((b) => b.lines), ...page.lines.keys()]);
  const all = [...chars.keys()];
  const seen = all.filter((i) => chars[i]?.mode !== 3);
  const apart = seen.length === all.length || seen.length === 0 ? [] : [seen, all.filter((i) => chars[i]?.mode === 3 || (chars[i]?.obj ?? 0) < 0)];
  const [twice, raised] = [drawnTwice(chars), raisedOn(chars)];
  const whole = [all, ...apart, [...lines].flatMap((l) => orderOf(page.lines[l], chars))];
  const orders = raised.size === 0 ? whole : [...whole, ...whole.map((order) => order.filter((i) => i === null || !raised.has(i)))];
  const now = { twice, raised, orders: orders.map((order) => lettersOf(chars, order, twice)) };
  ordered.set(chars, now);
  return now;
}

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
