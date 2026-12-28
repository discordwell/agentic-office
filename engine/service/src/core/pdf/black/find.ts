// Where a file's pages have some words, in whatever way they are drawn: whole words, in large or small letters, over a
// line's end, set letter by letter, and also where no viewer shows them.
import type { EngineDoc } from "@agentic-office/contracts";
import type { Rect } from "@agentic-office/types";
import type { PageModel } from "../read/index.ts";
import { lineChars } from "../words/printed.ts";
import { flat, isOne, isRunOn, type Place } from "./telling.ts";

type Char = Awaited<ReturnType<EngineDoc["chars"]>>[number];

/** Words on a page: a box for each line that they stand on, and how the page spells them, by the places of its characters. */
export interface Spot extends Place {
  readonly boxes: readonly Rect[];
}

/** One letter of a text that is searched: what it says, the characters it is, an accent that is drawn by itself among them, and whether it goes on with the one before. */
interface Letter {
  readonly ch: string;
  readonly is: number[];
  readonly joins: boolean;
}

/** An accent as a sign of its own, which typesetters draw first and the letter under it after. */
const ACCENT = /^[`^~\u00a8\u00af\u00b4\u00b8\u02c6\u02c7\u02d8-\u02dd]$/u;
const standsOver = (accent: Char, letter: Char | undefined): boolean =>
  letter !== undefined && /^\p{L}/u.test(letter.ch) && Math.min(accent.rect.x1, letter.rect.x1) - Math.max(accent.rect.x0, letter.rect.x0) > (accent.rect.x1 - accent.rect.x0) / 2;

/** The characters in an order, as letters alone. A hyphen at a line's end parts a word that goes on; any other sign parts words. */
function lettersOf(chars: readonly Char[], order: readonly (number | null)[]): Letter[] {
  const out: Letter[] = [];
  let joins = false;
  let over: number[] = [];
  order.forEach((i, k) => {
    const c = i === null ? undefined : chars[i];
    // A letter that is two units of UTF-16 is given as two characters, one after the other.
    const [half, rest] = [order[k - 1], order[k + 1]];
    if (i !== null && c !== undefined && /^[\udc00-\udfff]$/.test(c.ch) && /^[\ud800-\udbff]$/.test(chars[half ?? -1]?.ch ?? "")) return;
    const pair = /^[\ud800-\udbff]$/.test(c?.ch ?? "") && rest != null ? [rest] : [];
    const said = c === undefined ? "" : flat(`${c.ch}${pair.map((r) => chars[r]?.ch ?? "").join("")}`);
    if (i !== null && c !== undefined && ACCENT.test(c.ch) && standsOver(c, chars[order[k + 1] ?? -1])) {
      over.push(i);
      return;
    }
    const before = joins && said === "" && /^[\p{M}\u0640]+$/u.test(c?.ch ?? "") ? out.at(-1) : undefined;
    if (i !== null && before !== undefined) {
      before.is.push(i);
      return;
    }
    if (i === null || said === "") {
      const hyphen = c !== undefined && /[-\u00ad\u0002\u2010]/u.test(c.ch) && (order[k + 1] === null || (chars[order[k + 1] ?? -1]?.ch.trim() ?? "") === "");
      const after = k > 0 ? chars[order[k - 1] ?? -1]?.ch : undefined;
      joins = joins && (hyphen || (after !== undefined && /[-\u00ad\u0002\u2010]/u.test(after) && (c === undefined || c.ch.trim() === "")));
      return;
    }
    for (const ch of said) {
      out.push({ ch, is: [i, ...pair, ...over], joins });
      [joins, over] = [true, []];
    }
  });
  return out;
}

/** Where the letters say it. `longer`: a part of a longer word, which is left. What begins or ends within a letter is another word. */
function hitsIn(letters: readonly Letter[], want: readonly string[]): { readonly at: readonly number[]; readonly longer: boolean }[] {
  return letters.flatMap((first, at) => {
    const end = at + want.length;
    if (first.ch !== want[0] || !want.every((ch, k) => letters[at + k]?.ch === ch)) return [];
    // A figure after a name, as a footnote's, is no part of it, nor is a letter after a number.
    const goesOn = (k: number): boolean => letters[k]?.joins === true && !isRunOn(letters[k - 1]?.ch) && !isRunOn(letters[k]?.ch) && /\p{N}/u.test(letters[k - 1]?.ch ?? "") === /\p{N}/u.test(letters[k]?.ch ?? "");
    const longer = goesOn(at) || goesOn(end);
    if (!longer && [at, end].some((k) => letters[k]?.joins === true && isOne(letters[k - 1]?.ch, letters[k]?.ch))) return [];
    return [{ at: letters.slice(at, end).flatMap((l) => l.is), longer }];
  });
}

const area = (r: Rect): number => Math.max(0, r.x1 - r.x0) * Math.max(0, r.bottom - r.top);
const around = (a: Rect, b: Rect): Rect => ({ x0: Math.min(a.x0, b.x0), top: Math.min(a.top, b.top), x1: Math.max(a.x1, b.x1), bottom: Math.max(a.bottom, b.bottom) });

/** The boxes round letters, one for those of a line. */
function boxesOf(chars: readonly Char[], hit: readonly number[]): Rect[] {
  const out: { box: Rect; ink: number }[] = [];
  for (const i of new Set(hit)) {
    const c = chars[i];
    if (c === undefined) continue;
    const last = out.at(-1);
    const size = Math.max(4, c.size);
    const box = last === undefined ? c.rect : around(last.box, c.rect);
    const near = last !== undefined && area(box) <= 2.5 * (last.ink + area(c.rect)) && Math.min(Math.max(c.rect.x0 - last.box.x1, last.box.x0 - c.rect.x1), Math.max(c.rect.top - last.box.bottom, last.box.top - c.rect.bottom)) < size;
    if (last !== undefined && near) out[out.length - 1] = { box, ink: last.ink + area(c.rect) };
    else out.push({ box: c.rect, ink: area(c.rect) });
  }
  return out.map((o) => o.box);
}

/** Each place of the words on a page: in the order that PDFium reads its characters in, and in the order of its lines. `longer`: those in longer words alone. */
export function wordsAt(page: PageModel, chars: readonly Char[], words: string, longer = false): Spot[] {
  const want = [...[...words].map(flat).join("")];
  if (want.length === 0) return [];
  const read = [...page.blocks.flatMap((b) => b.lines), ...page.lines.keys()].filter((l, k, all) => all.indexOf(l) === k);
  const byLine = read.flatMap((l): (number | null)[] => {
    const line = page.lines[l];
    if (line === undefined) return [];
    const own = lineChars(line, chars);
    if (own === null) return [];
    // A blank of the line's text parts its words.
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
  });
  const hits = [chars.map((_, i) => i), byLine].flatMap((order) => hitsIn(lettersOf(chars, order), want)).flatMap((h) => (h.longer === longer ? [h.at] : []));
  const seen = new Set<string>();
  return hits.flatMap((hit) => {
    const key = [...hit].sort((a, b) => a - b).join();
    // One order may leave out an accent that the other has.
    if (seen.has(key) || hits.some((h) => h.length > hit.length && hit.every((i) => h.includes(i)))) return [];
    seen.add(key);
    return [{ boxes: boxesOf(chars, hit), from: Math.min(...hit), to: Math.max(...hit) + 1, said: [...new Set(hit)].map((i) => chars[i]?.ch ?? "").join("") }];
  });
}
