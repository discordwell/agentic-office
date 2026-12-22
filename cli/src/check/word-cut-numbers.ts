// A number whose groups stand apart by plain spaces, "1 410 000", cut in two where a drawn line of a Word file ends, so
// that a reader meets "1 410" and "000" apart. Only one a drawn page shows so is named, and one no unit tells from two
// numbers side by side is none.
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

export function cutNumbers({ pages, lines, placing }: Laid): CutNumber[] {
  const drawn = new Map<number, Drawn[]>();
  pages.forEach((p, i) =>
    p.lines.forEach((l, k) => {
      const at = placing.of[i]?.[k] ?? -1;
      if (at >= 0) drawn.set(at, [...(drawn.get(at) ?? []), ...l.split("\t").map((t) => ({ text: t.trim(), page: p.page }))]);
    }),
  );
  return lines.flatMap((l, at): CutNumber[] =>
    [...Map.groupBy(numbersIn(l.words), (n) => n)].flatMap(([number, all]) => {
      const own = drawn.get(at) ?? [];
      const whole = own.reduce((n, d) => n + d.text.split(number).length - 1, 0);
      const cut = whole < all.length ? cutIn(number, own) : null;
      return cut === null ? [] : [cut];
    }),
  );
}

/** What is said of those not cut before. */
export function cutSaid(now: readonly CutNumber[], was: readonly CutNumber[]): Finding[] {
  const had = new Set(was.map((c) => c.number));
  const all = now.filter((c, k) => !had.has(c.number) && now.findIndex((x) => x.number === c.number) === k);
  if (all.length === 0) return [];
  const each = all.slice(0, NAMED).map((c) => `"${c.number}" after "${c.left}" on page ${c.page}`);
  const more = all.length > NAMED ? [`${all.length - NAMED} more`] : [];
  return [
    {
      key: `cut numbers ${all.map((c) => c.number).join("|")}`,
      at: "the text, as LibreOffice ends the lines",
      seen: `${all.length === 1 ? "a number is" : "numbers are"} cut in two at the end of a line: ${listed([...each, ...more])}`,
      fix: "Put no-break spaces (U+00A0) between the groups of each number, so that it stays on one line",
      rank: 2,
    },
  ];
}
