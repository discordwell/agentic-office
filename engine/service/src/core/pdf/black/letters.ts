// A page's letters in the orders in which they are searched for words: what each says, and what stands between it and the
// one before. A letter that is drawn twice at one place is one, and the numbers of notes part no name.
import type { EngineDoc } from "@agentic-office/contracts";
import type { PageModel, TextLine } from "../read/index.ts";
import { lineChars } from "../words/printed.ts";
import { flat, isOne, isRunOn } from "./telling.ts";

export type Char = Awaited<ReturnType<EngineDoc["chars"]>>[number];

/** One letter of a text that is searched: what it says, as the page has it too, and the characters it is, an accent that is drawn by itself among them, and the same letter drawn there again. */
export interface Letter {
  readonly ch: string;
  said: string;
  readonly is: number[];
  /** What stands between it and the one before: nothing, a line's end after a hyphen, a sign that the file gives no meaning, a blank that nobody drew and PDFium guesses, or what parts words. */
  readonly gap: "" | "-\n" | "\ufffd" | "\u200a" | " ";
}
const isGoing = (gap: Letter["gap"]): boolean => gap === "" || gap === "-\n";
const isJoined = (l: Letter | undefined): boolean => l !== undefined && isGoing(l.gap);
/** A sign that may be a part of a letter, or one of its own, and is told as neither. */
const UNTOLD = /^[\0\u0001\u0003-\u0008\u000e-\u001f\ue000-\uf8ff\ufffd]$/u;

/** An accent as a sign of its own, which typesetters draw first and the letter under it after. */
const ACCENT = /^[`^~\u00a8\u00af\u00b4\u00b8\u02c6\u02c7\u02d8-\u02dd]$/u;
const standsOver = (accent: Char, letter: Char | undefined): boolean =>
  letter !== undefined && /^\p{L}/u.test(letter.ch) && Math.min(accent.rect.x1, letter.rect.x1) - Math.max(accent.rect.x0, letter.rect.x0) > (accent.rect.x1 - accent.rect.x0) / 2;

/** What a character is to a search: the letters that it says, and what it does to those beside it. */
interface Sign {
  readonly said: string;
  readonly half: "first" | "second" | null;
  readonly isAccent: boolean;
  readonly isMark: boolean;
  readonly isHyphen: boolean;
  readonly isUntold: boolean;
  readonly isBlank: boolean;
}
const signOf = (ch: string): Sign => ({
  said: flat(ch),
  half: /^[\ud800-\udbff]$/.test(ch) ? "first" : /^[\udc00-\udfff]$/.test(ch) ? "second" : null,
  isAccent: ACCENT.test(ch),
  isMark: /^[\p{M}\u0640]+$/u.test(ch),
  isHyphen: /[-\u00ad\u0002\u2010]/u.test(ch),
  isUntold: UNTOLD.test(ch),
  isBlank: ch.trim() === "",
});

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
export const farApart = (a: Char, b: Char): boolean => {
  const size = Math.max(4, a.size, b.size);
  return Math.max(a.rect.x0 - b.rect.x1, b.rect.x0 - a.rect.x1, a.rect.top - b.rect.bottom, b.rect.top - a.rect.bottom) > FAR * size;
};

/** The characters in an order, as letters alone. A hyphen at a line's end parts a word that goes on; any other sign parts words. */
export function lettersOf(chars: readonly Char[], order: readonly (number | null)[], twice: ReadonlyMap<number, number>): Letter[] {
  const out: Letter[] = [];
  const [first, signs] = [new Map<number, Letter>(), new Map<string, Sign>()];
  const sign = (i: number | null | undefined): Sign | undefined => {
    const ch = chars[i ?? -1]?.ch;
    if (ch === undefined) return undefined;
    const now = signs.get(ch) ?? signOf(ch);
    signs.set(ch, now);
    return now;
  };
  let gap: Letter["gap"] = " ";
  let over: number[] = [];
  let last: Char | undefined;
  order.forEach((i, k) => {
    const [c, is] = [chars[i ?? -1], sign(i)];
    if (i === null || c === undefined || is === undefined) {
      gap = isGoing(gap) && sign(order[k - 1])?.isHyphen === true ? "-\n" : " ";
      return;
    }
    // A letter that is two units of UTF-16 is given as two characters, one after the other.
    if (is.half === "second" && sign(order[k - 1])?.half === "first") return;
    const again = first.get(twice.get(i) ?? i);
    if (again !== undefined) {
      again.is.push(i);
      return;
    }
    const rest = order[k + 1];
    const pair = is.half === "first" && rest != null ? [rest] : [];
    const text = `${c.ch}${pair.map((r) => chars[r]?.ch ?? "").join("")}`;
    const said = pair.length === 0 ? is.said : flat(text);
    if (is.isAccent && standsOver(c, chars[rest ?? -1])) {
      over.push(i);
      return;
    }
    const before = isGoing(gap) && said === "" && is.isMark ? out.at(-1) : undefined;
    if (before !== undefined) {
      before.is.push(i);
      before.said += text;
      return;
    }
    if (said === "") {
      if (gap !== " " && is.isUntold) {
        gap = "\ufffd";
        return;
      }
      const goes = is.isHyphen ? rest === null || (sign(rest)?.isBlank ?? true) : is.isBlank && sign(order[k - 1])?.isHyphen === true;
      gap = isGoing(gap) && goes ? "-\n" : gap !== " " && c.ch === " " && c.obj < 0 ? "\u200a" : " ";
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
export const goesOn = (letters: readonly Letter[], k: number): boolean =>
  isJoined(letters[k]) && !isRunOn(letters[k - 1]?.ch) && !isRunOn(letters[k]?.ch) && /\p{N}/u.test(letters[k - 1]?.ch ?? "") === /\p{N}/u.test(letters[k]?.ch ?? "");
/** Whether a place between two letters is within one of them. */
export const withinOne = (letters: readonly Letter[], k: number): boolean => isJoined(letters[k]) && isOne(letters[k - 1]?.ch, letters[k]?.ch);
export const saidBy = (letters: readonly Letter[]): string => letters.map((l, k) => `${k === 0 || l.gap === "\ufffd" ? "" : l.gap}${l.said}`).join("");

/** What a line prints, by its characters, a blank of its text between its words and at its end. */
export function orderOf(line: TextLine | undefined, chars: readonly Char[]): (number | null)[] {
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

/** A page ready to be searched: its letters in the order that PDFium reads its characters in, those that are seen alone too where others lie under them, and in the order of its lines, each also without the numbers of notes. */
export interface Lettered {
  readonly page: PageModel;
  readonly chars: readonly Char[];
  readonly twice: ReadonlyMap<number, number>;
  readonly raised: ReadonlySet<number>;
  /** Each order, and all that it says. */
  readonly orders: readonly { readonly letters: readonly Letter[]; readonly text: string }[];
}
export function lettered(page: PageModel, chars: readonly Char[]): Lettered {
  const lines = new Set([...page.blocks.flatMap((b) => b.lines), ...page.lines.keys()]);
  const all = [...chars.keys()];
  const seen = all.filter((i) => chars[i]?.mode !== 3);
  const apart = seen.length === all.length || seen.length === 0 ? [] : [seen, all.filter((i) => chars[i]?.mode === 3 || (chars[i]?.obj ?? 0) < 0)];
  const [twice, raised] = [drawnTwice(chars), raisedOn(chars)];
  const whole = [all, ...apart, [...lines].flatMap((l) => orderOf(page.lines[l], chars))];
  const orders = raised.size === 0 ? whole : [...whole, ...whole.map((order) => order.filter((i) => i === null || !raised.has(i)))];
  return { page, chars, twice, raised, orders: orders.map((order) => lettersOf(chars, order, twice)).map((letters) => ({ letters, text: letters.map((l) => l.ch).join("") })) };
}
