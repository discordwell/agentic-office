// How long it is from one day to another, as a text says it: "14 nights", "2 weeks", "10 working days". A stretch of
// days is counted with its last day or without it, and from a Monday to the Friday of the next week are two weeks.
import { datesIn, type Day } from "./dates.ts";

/** A stretch of time in words: "14 nights", with where they stand. */
export interface Stretch {
  readonly text: string;
  readonly at: number;
  readonly n: number;
  readonly of: "night" | "day" | "working day" | "week" | "month" | "year";
}
/** A day with the words that say it, as a count of days since 1970, and whether they give its year. */
export interface Moment {
  readonly text: string;
  readonly at: number;
  readonly n: number;
  readonly hasYear: boolean;
}

const UNITS: readonly (readonly [Stretch["of"], string])[] = [
  ["working day", "(?:working|business) days?|arbeitstagen?|werktagen?|jours ouvrés"],
  ["night", "nights?|nächten?|nuits?"],
  ["day", "days?|tagen?|jours?"],
  ["week", "weeks?|wochen?|semaines?"],
  ["month", "months?|monaten?|mois"],
  ["year", "years?|jahren?|ans?|années?"],
];
const WORDS = "one two three four five six seven eight nine ten eleven twelve thirteen fourteen fifteen sixteen seventeen eighteen nineteen twenty".split(" ");
const STRETCH = new RegExp(`(?<![\\p{L}\\p{N}.,-])(?<n>\\d{1,3}|${WORDS.join("|")})[ -](?:${UNITS.map(([, w], k) => `(?<u${k}>${w})`).join("|")})(?![\\p{L}])`, "giu");

/** Each stretch of days that a text says. */
export function stretchesIn(text: string): Stretch[] {
  return [...text.matchAll(STRETCH)].flatMap((m): Stretch[] => {
    const g = m.groups ?? {};
    const unit = UNITS.find((_, k) => g[`u${k}`] !== undefined);
    const n = WORDS.indexOf((g["n"] ?? "").toLowerCase()) + 1 || Number(g["n"]);
    return unit === undefined || !(n > 0) ? [] : [{ text: m[0], at: m.index, n, of: unit[0] }];
  });
}

const DAY = 86_400_000;
const HALF_YEAR = 183;
/** A year that stands for one that no word gives: its days of the week mean nothing. */
const COMMON = 2026;
const countOf = ({ y, m, d }: Day, year: number): number => Date.UTC(y ?? year, m - 1, d ?? 1) / DAY;
/** 0 for a Sunday. */
const weekday = (n: number): number => (n + 4) % 7;
const SHORT = /(?<![\p{N}\p{L}.,/-])(\d{1,2})(?:st|nd|rd|th|\.)? ?(?:[–—-]|to|until|till|bis|au) ?$/iu;

/** Which of two readings the dates in digits have, "03/04/2027", by one beside them that has a day past the 12th; null where none tells. */
export function orderIn(texts: readonly string[]): 0 | 1 | null {
  for (const t of texts)
    for (const m of t.matchAll(/(?<!\d)(\d{1,2})[/-](\d{1,2})[/-](?:\d{4}|\d{2})(?!\d)/gu)) {
      if (Number(m[1]) > 12) return 0;
      if (Number(m[2]) > 12) return 1;
    }
  return null;
}

/** The days a text gives, in its order, a year taken from another where the words leave it out; with "3 to 17 June" as two. */
export function momentsIn(text: string, year?: number, order: 0 | 1 | null = orderIn([text])): Moment[] {
  const all = datesIn(text).filter((d) => d.days[0]?.d != null);
  const own = all.flatMap((d) => d.days[0]?.y ?? [])[0] ?? year;
  const hasYear = own !== undefined;
  const found = all.flatMap((date): (Moment & { readonly isBare: boolean })[] => {
    const day = date.days.length > 1 ? date.days[order ?? 2] : date.days[0];
    if (day === undefined) return [];
    const [n, isBare] = [countOf(day, own ?? COMMON), day.y === null];
    const start = Number(SHORT.exec(text.slice(0, date.at))?.[1] ?? 0);
    const first = start < 1 || start >= (day.d ?? 0) ? [] : [{ text: date.text.replace(/\d{1,2}/u, String(start)), at: SHORT.exec(text.slice(0, date.at))?.index ?? 0, n: n - (day.d ?? 0) + start, hasYear, isBare }];
    return [...first, { text: date.text, at: date.at, n, hasYear, isBare }];
  });
  // "20 December to 3 January 2028" begins in the year before.
  return found.map(({ isBare, ...m }, k) => {
    const next = found[k + 1];
    return isBare && next !== undefined && next.n < m.n - HALF_YEAR ? { ...m, n: m.n - 365 } : m;
  });
}

/** The working days from one day to another, both with it. */
function workingDays(from: number, to: number): number {
  let n = 0;
  for (let k = from; k <= to; k++) if (weekday(k) % 6 !== 0) n++;
  return n;
}
function monthsOf(from: number, to: number): number {
  const [a, b] = [from, to].map((n) => new Date(n * DAY)) as [Date, Date];
  return (b.getUTCFullYear() - a.getUTCFullYear()) * 12 + b.getUTCMonth() - a.getUTCMonth() + (a.getUTCDate() === b.getUTCDate() ? 0 : Number.NaN);
}

/** Days past which nobody counts them one by one, or in weeks. */
const FAR = 366 * 2;
/** Whether it is as long from one day to another as a stretch says, in one of the ways people count. */
export function isAsLong(from: number, to: number, { n, of }: Stretch): boolean {
  const by = to - from;
  if (of === "month" || of === "year") return [to, to + 1].some((end) => by >= 0 && monthsOf(from, end) === n * (of === "year" ? 12 : 1));
  if (by < 0 || by > FAR) return false;
  if (of === "night") return by === n;
  if (of === "day") return by === n || by + 1 === n;
  if (of === "working day") return [workingDays(from, to), workingDays(from, to) - 1].includes(n);
  return [by, by + 1, by + 3].includes(n * 7);
}
const WEEKS = 520;
/** How long it is, as a stretch of its kind says it, or in days where it is no whole number of weeks or months. */
export function lengthLike(from: number, to: number, { of }: Stretch): string {
  const by = to - from;
  const whole = of === "week" || of === "month" || of === "year" ? Array.from({ length: WEEKS }, (_, k) => k + 1).find((n) => isAsLong(from, to, { text: "", at: 0, n, of })) : undefined;
  const [n, unit] = whole !== undefined ? [whole, of] : of === "night" ? [by, of] : of === "working day" ? [workingDays(from, to), of] : [by + (of === "day" ? 0 : 1), "day"];
  return `${n} ${unit}${n === 1 ? "" : "s"}`;
}

/** Whether one day follows another at once: the same, the next, or the Monday after a Friday. */
export const follows = (from: Moment, to: Moment): boolean => {
  const by = to.n - from.n;
  return by === 0 || by === 1 || (by === 3 && from.hasYear && weekday(from.n) === 5) || (by === 2 && from.hasYear && weekday(from.n) === 6);
};
