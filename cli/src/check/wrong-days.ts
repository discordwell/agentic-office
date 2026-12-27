// Days that are not their dates', in what came into a file since it was as it was: a day of the week, "Friday 5 May
// 2027" on a Wednesday (../wrong-weekday.ts), and one that the calendar sets for the year, "Easter Sunday, 29 March 2027".
// A row is read too, where one cell under a heading for dates holds a date, and another nothing but such a day's name.
// Which of the two is meant the file does not say. And days that no month has, "31 June", as one put off by a month
// comes out.
import { bookLines, deckLines, pdfLines, wordLines, wordRead, type Finding, type Lines, type LinesPart as Part } from "@agentic-office/service/ao/check";
import { namesDay, wrongDays } from "../wrong-weekday.ts";
import { once, type BookLook, type DeckLook, type PdfLook, type WordLook } from "./parts.ts";

type Line = Part["lines"][number];

const DAYS = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
const MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];

const at = (y: number, month: number, d: number): Date => new Date(Date.UTC(y, month, d));

/** Easter Sunday by the Gregorian calendar (Meeus, Jones and Butcher). */
function easter(y: number): Date {
  const [a, b, c] = [y % 19, Math.floor(y / 100), y % 100];
  const h = (19 * a + b - Math.floor(b / 4) - Math.floor((b - Math.floor((b + 8) / 25) + 1) / 3) + 15) % 30;
  const l = (32 + 2 * (b % 4) + 2 * Math.floor(c / 4) - h - (c % 4)) % 7;
  const n = h + l - 7 * Math.floor((a + 11 * h + 22 * l) / 451) + 114;
  return at(y, Math.floor(n / 31) - 1, (n % 31) + 1);
}
const fromEaster = (days: number) => (y: number): Date => new Date(easter(y).getTime() + days * 86_400_000);
/** The days that the calendar sets, each with its date in a year. */
const SET: Readonly<Record<string, (y: number) => Date>> = {
  ...{ "good friday": fromEaster(-2), "easter sunday": fromEaster(0), "easter monday": fromEaster(1) },
  ...{ "christmas eve": (y) => at(y, 11, 24), "christmas day": (y) => at(y, 11, 25), "boxing day": (y) => at(y, 11, 26) },
  ...{ "new year's eve": (y) => at(y, 11, 31), "new year's day": (y) => at(y, 0, 1) },
};
const setIn = (name: string): ((y: number) => Date) | undefined => SET[name.toLowerCase().replace("’", "'")];
const NAME = Object.keys(SET).join("|").replaceAll("'", "['’]");
const NAMES = new RegExp(`(?<![\\p{L}])(?:${NAME})(?![\\p{L}])`, "giu");
const namesSet = (text: string): boolean => text.search(NAMES) >= 0;
/** A holiday kept on another day than its own, and churches that go by another calendar. */
const OTHERWISE = /\b(?:substitute|observed|in lieu|instead|moved|orthodox|coptic|julian)\b/iu;

const DATE = `(?:(?<d1>\\d{1,2})(?:st|nd|rd|th)? (?<m1>\\p{L}{3,9})\\.?,? (?<y1>\\d{4})|(?<m2>\\p{L}{3,9})\\.? (?<d2>\\d{1,2})(?:st|nd|rd|th)?,? (?<y2>\\d{4})|(?<y3>\\d{4})-(?<m3>\\d{2})-(?<d3>\\d{2})|(?<a>\\d{1,2})[/.](?<b>\\d{1,2})[/.](?<y4>\\d{4}))(?![\\d/])`;
const DATES = new RegExp(`(?<![\\d/.])${DATE}`, "giu");
/** The days that a date's words can mean: two for "05/04/2027", read either way round; none for what is no date. */
function readingsOf({ d1, m1, y1, m2, d2, y2, y3, m3, d3, a, b, y4 }: Readonly<Record<string, string | undefined>>): Date[] {
  const named = (m = ""): number => MONTHS.findIndex((n) => (m.length > 3 && !/^sept$/iu.test(m) ? n.toLowerCase() === m.toLowerCase() : n.slice(0, 3).toLowerCase() === m.slice(0, 3).toLowerCase()));
  const read: readonly (readonly [string | undefined, number, string | undefined])[] =
    m1 !== undefined ? [[y1, named(m1), d1]] : m2 !== undefined ? [[y2, named(m2), d2]] : y3 !== undefined ? [[y3, Number(m3) - 1, d3]] : [[y4, Number(b) - 1, a], [y4, Number(a) - 1, b]];
  return read.flatMap(([y, month, d]) => {
    const day = at(Number(y), month, Number(d));
    return month >= 0 && Number(y) >= 1900 && day.getUTCMonth() === month && day.getUTCDate() === Number(d) ? [day] : [];
  });
}

/** A day that does not fit its date: the two as they stand, by which it is known in both files, and what a reader is told. */
interface Wrong {
  readonly key: string;
  readonly said: string;
  /** Of a row, the headings of its date and of its day. */
  readonly under?: string;
}

/** The one day of a sentence that the calendar sets, right beside the one date in it. */
function setBeside(text: string): Wrong[] {
  if (!namesSet(text)) return [];
  const [names, dates] = [[...text.matchAll(NAMES)], [...text.matchAll(DATES)]];
  const [name, date] = [names[0], dates[0]];
  if (name === undefined || date === undefined || names.length > 1 || dates.length > 1 || OTHERWISE.test(text)) return [];
  const [first, second] = name.index < date.index ? [name, date] : [date, name];
  if (!/^,? ?(?:is |on |falls on |[(–:-] ?)?(?:\p{L}+day,? )?$/iu.test(text.slice(first.index + first[0].length, second.index))) return [];
  return apart(name[0], date[0], readingsOf(date.groups ?? {}), "");
}

/** `name` beside a date that is another day; none where one reading of the date is that day. */
function apart(name: string, date: string, days: readonly Date[], cell: string): Wrong[] {
  const [day] = days;
  const set = setIn(name);
  const week = DAYS.findIndex((d) => d.slice(0, 3) === name.slice(0, 3));
  if (day === undefined || days.some((d) => (set === undefined ? d.getUTCDay() === week : d.getTime() === set(d.getUTCFullYear()).getTime()))) return [];
  const own = set?.(day.getUTCFullYear());
  const is = own === undefined ? `a ${DAYS[day.getUTCDay()] ?? ""}` : `and in ${day.getUTCFullYear()} it is ${own.getUTCDate()} ${MONTHS[own.getUTCMonth()] ?? ""}`;
  return [{ key: `${name} ${date}`, said: `"${name}"${cell === "" ? "" : ` (${cell})`} stands beside ${date}, ${is}` }];
}

const DATE_HEAD = /^(?:(?:the |uk |calendar )?date|day|when)$/iu;
const DAY_HEAD = /^(?:day|weekday|day of (?:the )?week|dow)$/iu;
const WEEKDAY = /^(?:Mon|Tues?|Wed(?:nes)?|Thu(?:rs)?|Fri|Sat(?:ur)?|Sun)(?:day)?\.?$/u;
const SET_DAY = new RegExp(`^(?:${NAME})$`, "iu");
const WHOLE = new RegExp(`^(?:\\p{L}+\\.?,? )?${DATE}(?: \\d{1,2}:\\d{2}(?::\\d{2})?)?$`, "iu");

/** Each day's name in a row beside the row's one date, and whether it is that date's. */
function daysInRow({ cells, heads }: Line): { readonly under: string; readonly wrong: readonly Wrong[] }[] {
  const held = [...(cells ?? [])];
  const names = held.filter(([col, c]) => c.formula === null && (SET_DAY.test(c.shown) || (WEEKDAY.test(c.shown) && DAY_HEAD.test(heads.get(col) ?? ""))));
  if (names.length === 0) return [];
  const dates = held.flatMap(([col, { shown }]) => (DATE_HEAD.test(heads.get(col) ?? "") ? [{ col, m: WHOLE.exec(shown) }] : [])).flatMap(({ col, m }) => (m === null ? [] : [{ col, m }]));
  const [date] = dates;
  if (date === undefined || dates.length > 1 || held.some(([, c]) => OTHERWISE.test(c.shown))) return [];
  return names.map(([col, c]) => {
    const under = `${heads.get(date.col) ?? ""}|${heads.get(col) ?? ""}`;
    return { under, wrong: apart(c.shown, date.m[0], readingsOf(date.m.groups ?? {}), c.at).map((w) => ({ ...w, under })) };
  });
}
const inRow = (l: Line): Wrong[] => daysInRow(l).flatMap((d) => d.wrong);

/** The headings, by part, under which no more days than not were their dates': of a list of calls, the day that each wants a boat for. */
function ofOthers(parts: readonly Part[]): ReadonlySet<string> {
  const rows = parts.flatMap((p) => p.lines.flatMap(daysInRow).map((d) => ({ at: `${p.name} ${d.under}`, off: d.wrong.length > 0 })));
  return new Set([...Map.groupBy(rows, (r) => r.at)].flatMap(([at, all]) => (all.length > 1 && all.filter((r) => r.off).length * 2 >= all.length ? [at] : [])));
}

/** Those of a sentence: "Easter Sunday, 29 March 2027" is told as the one day it is. */
function inText(text: string): Wrong[] {
  const set = setBeside(text);
  return set.length > 0 ? set : wrongDays(text).map((w) => ({ key: w.said, said: `"${w.said}", but ${w.right}` }));
}

const wrongIn = (l: Line): Wrong[] => [...(l.cells === null ? [l.said] : [...l.cells.values()].map((c) => c.shown)).flatMap(inText), ...inRow(l)];

const LENGTHS = [31, 29, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
const MONTH = MONTHS.map((m) => (m.length < 5 ? m : `${m.slice(0, 3)}(?:${m === "September" ? "t|" : ""}${m.slice(3)})?`)).join("|");
/** "31 June 2031", "June 31, 2031"; without a year only after a word that leads to a day, as "31 June bookings" counts them. */
const NO_DAY = new RegExp(`(?<![\\p{L}\\d.,:/£$€–-])(?:(?<lead>(?:on|by|until|till|from|to|before|after|since|due|ends?|starts?|begins?)(?: the)? )?(?<d1>\\d{1,2})(?:st|nd|rd|th)? (?:of )?(?<m1>${MONTH})(?!\\p{L})(?:\\.?,? (?<y1>\\d{4})(?!\\d))?|(?<m2>${MONTH})\\.? (?<d2>\\d{1,2})(?:st|nd|rd|th)?,? (?<y2>\\d{4})(?!\\d))`, "giu");
/** The most that a day's number is mistyped to. */
const MOST = 39;
const noDays = (text: string): Wrong[] =>
  [...text.matchAll(NO_DAY)].flatMap((m): Wrong[] => {
    const { lead, d1, m1 = "", y1, d2, m2 = "", y2 } = m.groups ?? {};
    const [month, d, y] = [MONTHS.findIndex((n) => n.slice(0, 3).toLowerCase() === (m1 + m2).slice(0, 3).toLowerCase()), Number(d1 ?? d2), y1 ?? y2];
    const last = month === 1 && y !== undefined ? at(Number(y), 2, 0).getUTCDate() : (LENGTHS[month] ?? 31);
    // Excel has a 29 February 1900.
    if (d <= last || d > MOST || y === "1900" || (y === undefined && lead === undefined)) return [];
    const said = m[0].slice(lead?.length ?? 0);
    return [{ key: said, said: `it says "${said}", and ${MONTHS[month] ?? ""}${month === 1 && y !== undefined ? ` ${y}` : ""} has ${last} days` }];
  });

/** Those of a part that are told one by one; the rest are counted. */
const NAMED = 3;

interface Amiss {
  readonly key: string;
  readonly fix: string;
  readonly of: (l: Line) => Wrong[];
}
const NOT_ITS: Amiss = { key: "wrong day", fix: "Look up which of the two is meant, and set the other by it", of: wrongIn };
const NONE: Amiss = { key: "no day", fix: "Write the day that is meant, or, if it was given so, leave it and name this in your reply", of: (l) => (l.cells === null ? [l.said] : [...l.cells.values()].map((c) => c.shown)).flatMap(noDays) };

function wrongSince<R>(kind: Lines<R>, was: R | null, now: R): Finding[] {
  const [olds, news] = [once(() => (was === null ? [] : kind.parts(was))), kind.parts(now).filter((p) => p.chart !== true)];
  return [NOT_ITS, NONE].flatMap((amiss) => amissSince(amiss, olds, news));
}
function amissSince(amiss: Amiss, olds: () => readonly Part[], news: readonly Part[]): Finding[] {
  const found = news.map((p) => ({ p, all: [...new Map(p.lines.flatMap((l) => amiss.of(l)).map((w) => [w.key, w] as const)).values()] })).filter(({ all }) => all.length > 0);
  if (found.length === 0) return [];
  const had = new Set(olds().flatMap((p) => p.lines.flatMap((l) => amiss.of(l))).map((w) => w.key));
  const others = once(() => ofOthers(olds()));
  return found.flatMap(({ p, all }): Finding[] => {
    const fresh = all.filter((w) => !had.has(w.key) && (w.under === undefined || !others().has(`${p.name} ${w.under}`)));
    if (fresh.length === 0) return [];
    const more = fresh.length - NAMED;
    return [
      {
        key: `${amiss.key} ${p.name} ${fresh.map((w) => w.key).join("|")}`,
        at: p.name,
        seen: `${fresh.slice(0, NAMED).map((w) => w.said).join("; ")}${more > 0 ? `; and ${more} more` : ""}`,
        fix: amiss.fix,
        rank: 1,
      },
    ];
  });
}

export const wrongDaysInWord = ({ was, now }: WordLook): Finding[] => wrongSince(wordLines, was === null ? null : wordRead(was), wordRead(now));
export const wrongDaysInDeck = ({ was, now }: DeckLook): Finding[] => wrongSince(deckLines, was, now);
/** Whether a cell of the workbook names a day: most name none, and to read a large one line by line takes a second. */
function namesOne({ model }: BookLook["now"]): boolean {
  const texts = new Set(model.sheets.flatMap((s) => s.cells.rowNumbers().flatMap((r) => s.cells.row(r).flatMap(({ cached }) => (cached?.kind === "text" ? [cached.s] : [])))));
  return [...texts].some((t) => namesDay(t) || namesSet(t) || noDays(t).length > 0);
}
export const wrongDaysInBook = ({ was, now }: BookLook): Finding[] => (namesOne(now) ? wrongSince(bookLines, was, now) : []);
export const wrongDaysInPdf = ({ was, now }: PdfLook): Finding[] => wrongSince(pdfLines, was, now);
