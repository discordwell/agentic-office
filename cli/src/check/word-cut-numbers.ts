// A number whose groups stand apart by plain spaces, "1 410 000", cut in two where a drawn line of a Word file ends, so
// that a reader meets "1 410" and "000" apart. Only one a drawn page shows so is named, and one no unit tells from two
// numbers side by side is none. The sign § at a line's end, its number on the next, is found beside it.
import { listed, type Finding } from "@agentic-office/service/ao/check";
import type { Laid } from "../page-note.ts";

const GROUPED = /(?<![\d.,]|\d )\d{1,3}(?: \d{3})+(?! ?\d|[.,]\d{3})/gu;
const UNIT = "kr|kroner|kronor|nok|sek|dkk|isk|euros?|eur|€|£|\\$|usd|gbp|zł|pln|kč|czk|ft|huf|chf|₽|руб|%|m²|m2|m³|m3|km|kg|tonn?|liter|innbyggere|stk";
const BEFORE = new RegExp(`(?:^|[\\s(])(?:${UNIT})\\.? ?$`, "iu");
const AFTER = new RegExp(`^ ?(?:${UNIT})(?!\\p{L})`, "iu");
const NAMED = 3;

export interface CutNumber {
  readonly number: string;
  /** What the first line ends with. */
  readonly left: string;
  readonly page: number;
}

/** The numbers in groups that a line's words surely hold, as the file writes them. */
const numbersIn = (words: string): string[] =>
  [...words.matchAll(GROUPED)].flatMap((m) => {
    const [before, after] = [words.slice(0, m.index), words.slice(m.index + m[0].length)];
    return m[0].split(" ").length > 2 || BEFORE.test(before) || AFTER.test(after) ? [m[0]] : [];
  });

interface Drawn {
  readonly text: string;
  readonly page: number;
}

/** Where the drawn lines of one paragraph or row cut `number`; null where they do not. */
function cutIn(number: string, drawn: readonly Drawn[]): CutNumber | null {
  const groups = number.split(" ");
  for (let k = groups.length - 1; k > 0; k--) {
    const [left, right] = [groups.slice(0, k).join(" "), groups.slice(k).join(" ")];
    const at = drawn.findIndex((d) => new RegExp(`(?<![\\d.,]|\\d )${left}$`, "u").test(d.text));
    const goesOn = drawn.slice(at + 1).some((d) => new RegExp(`^${right}(?! ?\\d)`, "u").test(d.text));
    const on = drawn[at];
    if (on !== undefined && goesOn) return { number, left, page: on.page };
  }
  return null;
}

/** The drawn lines of each of the folder's lines, a cell's by itself. */
function drawnOf({ pages, placing }: Laid): Map<number, Drawn[]> {
  const drawn = new Map<number, Drawn[]>();
  pages.forEach((p, i) =>
    p.lines.forEach((l, k) => {
      const at = placing.of[i]?.[k] ?? -1;
      if (at >= 0) drawn.set(at, [...(drawn.get(at) ?? []), ...l.split("\t").map((t) => ({ text: t.trim(), page: p.page }))]);
    }),
  );
  return drawn;
}

export function cutNumbers(laid: Laid): CutNumber[] {
  const drawn = drawnOf(laid);
  return laid.lines.flatMap((l, at): CutNumber[] => {
    const own = drawn.get(at) ?? [];
    // A row's drawn lines hold its cells side by side; the folder's words of any line leave out signs, "€" with them.
    const words = l.row === undefined ? own.map((d) => d.text).join(" ") : l.words;
    return [...Map.groupBy(numbersIn(words), (n) => n)].flatMap(([number, all]) => {
      const whole = own.reduce((n, d) => n + d.text.split(number).length - 1, 0);
      const cut = whole < all.length ? cutIn(number, own) : null;
      return cut === null ? [] : [cut];
    });
  });
}

/** The numbers a line starts with whose § ends the line before; a row's cells stand side by side, so none in a table. */
export function cutSigns(laid: Laid): CutNumber[] {
  const drawn = drawnOf(laid);
  return laid.lines.flatMap((l, at): CutNumber[] =>
    l.row !== undefined
      ? []
      : (drawn.get(at) ?? []).flatMap((d, k, own) => {
          const number = /^\d+(?:[.:-]\d+)*/u.exec(own[k + 1]?.text ?? "")?.[0];
          return number === undefined || !/(?:^|\s)§$/u.test(d.text) ? [] : [{ number: `§ ${number}`, left: "§", page: d.page }];
        }),
  );
}

const AT = "the text, as LibreOffice ends the lines";
const first = (all: readonly string[]): string => listed([...all.slice(0, NAMED), ...(all.length > NAMED ? [`${all.length - NAMED} more`] : [])]);

/** What is said of the numbers and the signs cut now; `was`: the file as it was, null where that is not known. */
export function cutSaid(now: Laid, was: Laid | null): Finding[] {
  const had = new Set(was === null ? [] : cutNumbers(was).map((c) => c.number));
  const all = cutNumbers(now).filter((c, k, every) => !had.has(c.number) && every.findIndex((x) => x.number === c.number) === k);
  // A file that has plain spaces behind its § keeps its way.
  const signs = was?.pages.some((p) => p.lines.some((l) => /§ \d/u.test(l))) === true ? [] : cutSigns(now);
  const numbers: Finding = {
    key: `cut numbers ${all.map((c) => c.number).join("|")}`,
    at: AT,
    seen: `${all.length === 1 ? "a number is" : "numbers are"} cut in two at the end of a line: ${first(all.map((c) => `"${c.number}" after "${c.left}" on page ${c.page}`))}`,
    fix: "Put no-break spaces (U+00A0) between the groups of each number, so that it stays on one line",
    rank: 2,
  };
  const signed: Finding = {
    key: "cut signs",
    at: AT,
    seen: `a line ends with § and the next begins with its number: ${first(signs.map((c) => `"${c.number}" on page ${c.page}`))}`,
    fix: "Put a no-break space (U+00A0) behind each §, so that its number stays beside it",
    rank: 3,
  };
  return [...(all.length > 0 ? [numbers] : []), ...(signs.length > 0 ? [signed] : [])];
}
