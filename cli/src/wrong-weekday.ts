// Days of the week a save's own words give a date that falls on another: "Friday 5 May 2027", a Wednesday, which a
// reader finds before the event does. A day is read right before its date, "Friday, 5 May 2027" or "Friday, May 5,
// 2027", or in brackets after it, by the names of each language ao tells a text's language by (core/starters/language.ts);
// a date with no year falls on no one day. Words the file held before the save are the person's, and are not said.
import { dateNames, LANGUAGES, type DateNames } from "@agentic-office/service/core";
import type { Placed } from "./dates-said.ts";

const S = "[ \\u00a0]";
/** The small word some languages put between the day and its date: "Friday the 5th", "fredag den 5.". */
const THE = `(?:,?${S}(?:the|den|der|dem|le|el|il|dia|día|dnia|op))?,?${S}`;
const OF = `${S}(?:(?:of|de|di|del)${S})?`;
const START = "(?<![\\p{L}\\p{N}])";
const END = "(?![\\p{L}\\p{N}])";

/** What stands before the last of several days of the week: "Monday to ". */
const SPAN = `(?:${S}\\p{L}{1,6}${S}|${S}?[–—-]${S}?)$`;

interface Reading {
  /** Its days' names as they are looked for, lower case: most texts name a day in one language, and the search for a date beside it is slow. */
  readonly days: readonly string[];
  readonly re: RegExp;
  readonly span: RegExp;
  readonly names: DateNames;
  readonly english: boolean;
}

const quoted = (names: readonly string[]): string =>
  names.map((n) => n.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&")).join("|");

/** The forms of a day beside its date in a language: English takes its short day names too, which are no other word. */
function readingOf(tag: string): Reading {
  const n = dateNames(tag);
  const english = tag === "en";
  const days = english ? [...n.days, "Sun", "Mon", "Tues", "Tue", "Wed", "Thurs", "Thu", "Fri", "Sat"] : n.days;
  const [w, m] = [`(?<w>${quoted(days)})\\.?`, `(?<m>${quoted([...n.months, ...n.short])})\\.?`];
  const date = `(?<text>(?<d>\\d{1,2})(?:st|nd|rd|th|er|º|\\.)?${OF}${m}(?:,?${OF})(?<y>\\d{4}))`;
  const american = `(?<text>${m}${S}(?<d>\\d{1,2})(?:st|nd|rd|th)?,?${S}(?<y>\\d{4}))`;
  const forms = [date, ...(english ? [american] : [])];
  const re = new RegExp(
    forms
      .flatMap((f) => [`${START}${w}${THE}${f}${END}`, `${START}${f},?${S}\\(${w}\\)`])
      .join("|"),
    "giu",
  );
  return { days: days.map((d) => d.toLowerCase()), re, span: new RegExp(`${START}(?:${quoted(days)})\\.?${SPAN}`, "iu"), names: n, english };
}

let READINGS: readonly Reading[] | null = null;
const readings = (): readonly Reading[] => (READINGS ??= LANGUAGES.map(readingOf));
let NAMES: RegExp | null = null;
/** Whether a text has a day's name in any language, or the start of an English one. */
export const namesDay = (text: string): boolean =>
  (NAMES ??= new RegExp(`${START}(?:${quoted([...LANGUAGES.flatMap((l) => dateNames(l).days), "Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"])})`, "iu")).test(text);

/** Which of the names, long or short, `name` is; -1 for none. */
function at(long: readonly string[], short: readonly string[], name: string): number {
  const is = name.toLowerCase();
  const same = (n: string): boolean => n.toLowerCase().replace(/\.$/u, "") === is.replace(/\.$/u, "");
  const k = long.findIndex((n, i) => same(n) || same(short[i] ?? ""));
  return k >= 0 ? k : long.findIndex((n) => n.toLowerCase().startsWith(is));
}

export interface WrongDay {
  /** "Friday 5 May 2027". */
  readonly said: string;
  /** "5 May 2027 is a Wednesday", with the day's name in the words' own language where that is not English. */
  readonly right: string;
}

/** The dates of a text whose day of the week is another's, in the text's order. */
export function wrongDays(text: string): WrongDay[] {
  // Every form ends in a year; the search for the forms of all languages takes seconds on a long file without one.
  if (!/\d{4}/u.test(text)) return [];
  // A mark for bold or italic round the day alone stands between it and its date in a folder's line.
  const plain = text.replace(/\*+/gu, "");
  if (!namesDay(plain)) return [];
  const out = new Map<string, WrongDay>();
  const low = plain.toLowerCase();
  for (const r of readings().filter(({ days }) => days.some((d) => low.includes(d))))
    for (const g of plain.matchAll(r.re)) {
      const { w = "", d = "", m = "", y = "", text: date = "" } = g.groups ?? {};
      const { names } = r;
      const [day, month, year] = [Number(d), at(names.months, names.short, m), Number(y)];
      const real = new Date(Date.UTC(year, month, day));
      // Before 1800 a country's own calendar gave the day.
      if (year < 1800 || month < 0 || real.getUTCMonth() !== month || real.getUTCDate() !== day) continue;
      // "We sat 5 May 2027": an English short name is one with its capital.
      if (r.english && !/^\p{Lu}/u.test(w)) continue;
      // "Open Monday to Friday, 1 May 2031 to 30 September 2031": those are the days of each week.
      if (/^[^\d,]*,/u.test(g[0]) && r.span.test(plain.slice(0, g.index))) continue;
      const falls = real.getUTCDay();
      if (falls === at(names.days, names.shortDays, w)) continue;
      const english = dateNames("en").days[falls] ?? "";
      const own = r.english ? "" : ` (${names.days[falls] ?? ""})`;
      const said = g[0].trim();
      if (!out.has(said)) out.set(said, { said, right: `${date} is a ${english}${own}` });
    }
  return [...out.values()];
}

/** Days named in the line; past this many the rest are counted. */
const NAMED = 4;

/**
 * The receipt's line of the days of the week in the words a save wrote, `added` by place, that their dates do not fall
 * on; none for none. `had`: the texts of the file before the save, whose own words are not said.
 */
export function wrongDayLine(added: readonly Placed[], had: Iterable<string>): string[] {
  const found = new Map<string, WrongDay & { readonly at: string; more: number }>();
  for (const { at: place, text } of added)
    for (const x of wrongDays(text)) {
      const known = found.get(x.said);
      if (known === undefined) found.set(x.said, { ...x, at: place, more: 0 });
      else known.more++;
    }
  if (found.size === 0) return [];
  const before = [...had].join("\n").replace(/\*+/gu, "");
  const mine = [...found.values()].filter((x) => !before.includes(x.said));
  if (mine.length === 0) return [];
  const named = mine.slice(0, NAMED).map((x) => {
    const places = x.more === 0 ? "" : ` and ${x.more} more place${x.more === 1 ? "" : "s"}`;
    return `"${x.said}" (${x.at}${places}), but ${x.right}`;
  });
  const more = mine.length > NAMED ? `; and ${mine.length - NAMED} more` : "";
  return [`A day of the week this save wrote is not its date's: ${named.join("; ")}${more}.`];
}
