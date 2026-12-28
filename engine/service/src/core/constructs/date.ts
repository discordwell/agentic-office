// A date picker's date (ECMA-376 Part 1 17.5.2.7 and 17.5.2.18): words read as a date, and the date shown in the
// control's own format, the picture of a date field: d dd ddd dddd, M MM MMM MMMM, y yy yyyy, h H m s and am/pm, and
// 'quoted' text. Month and day names are English for an English or unnamed language, else the language's.

interface Day {
  readonly y: number;
  readonly m: number;
  readonly d: number;
  /** Its hour, minute and second; midnight where it has none, as a picked date's is. */
  readonly time?: readonly [h: number, m: number, s: number];
}
/** A language's names of the months and the days of the week, as a date writes them; the week from Sunday. */
export interface DateNames {
  readonly months: readonly string[];
  readonly short: readonly string[];
  readonly days: readonly string[];
  readonly shortDays: readonly string[];
}

const MONTHS = [
  "January",
  "February",
  "March",
  "April",
  "May",
  "June",
  "July",
  "August",
  "September",
  "October",
  "November",
  "December",
];
const DAYS = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
const ENGLISH: DateNames = {
  months: MONTHS,
  short: MONTHS.map((m) => m.slice(0, 3)),
  days: DAYS,
  shortDays: DAYS.map((d) => d.slice(0, 3)),
};

/** One name of each month or weekday in the language, as a date writes it ("января", not "январь"). */
function intlNames(lid: string): DateNames {
  const names = (type: "month" | "weekday", opts: Intl.DateTimeFormatOptions, days: readonly number[]): string[] => {
    const form = new Intl.DateTimeFormat(lid, { ...opts, calendar: "gregory", timeZone: "UTC" });
    return days.map((at) => form.formatToParts(at).find((p) => p.type === type)?.value ?? "");
  };
  const months = [...Array(12).keys()].map((k) => Date.UTC(2001, k, 15));
  // 2001-04-01 was a Sunday.
  const week = [...Array(7).keys()].map((k) => Date.UTC(2001, 3, 1 + k));
  return {
    months: names("month", { day: "numeric", month: "long" }, months),
    short: names("month", { day: "numeric", month: "short" }, months),
    days: names("weekday", { weekday: "long" }, week),
    shortDays: names("weekday", { weekday: "short" }, week),
  };
}

const known = new Map<string, DateNames>();

export function dateNames(lid: string | null): DateNames {
  if (lid === null || /^en(?:-|$)/iu.test(lid)) return ENGLISH;
  try {
    const names = known.get(lid) ?? intlNames(lid);
    known.set(lid, names);
    return names;
  } catch {
    // A language tag the runtime cannot read (the file's own w:lid).
    return ENGLISH;
  }
}

/** The format's pieces: 'quoted' text, am/pm, a run of one field letter, or other text. Case tells M from m; a day and a year take either. */
function piecesOf(format: string): string[] {
  const pieces = format.match(/'[^']*'|[aA][mM]\/[pP][mM]|([dDMyYhHms])\1*|[^'dDMyYhHmsaA]+|./gsu) ?? [];
  return pieces.map((p) => (/^[DY]+$/u.test(p) ? p.toLowerCase() : p));
}

const pad = (n: number): string => String(n).padStart(2, "0");
const weekday = (day: Day): number => new Date(Date.UTC(day.y, day.m - 1, day.d)).getUTCDay();

/** d or M by its run's length: the number, two digits, then the short name and the long one. */
const numberOrName = (
  n: number,
  value: number,
  names: readonly [readonly string[], readonly string[]],
  k: number,
): string =>
  n === 1 ? String(value) : n === 2 ? pad(value) : ((n === 3 ? names[0] : names[1])[k] ?? "");

function shownPiece(p: string, day: Day, names: DateNames): string {
  if (p.startsWith("'")) return p.slice(1, -1);
  const [hour, minute, second] = day.time ?? [0, 0, 0];
  if (/^am\/pm$/iu.test(p)) return (p.startsWith("A") ? ["AM", "PM"] : ["am", "pm"])[hour < 12 ? 0 : 1] ?? "";
  const n = p.length;
  const f = p.charAt(0);
  if (f === "d") return numberOrName(n, day.d, [names.shortDays, names.days], weekday(day));
  if (f === "M") return numberOrName(n, day.m, [names.short, names.months], day.m - 1);
  if (f === "y") return n <= 2 ? pad(day.y % 100) : String(day.y).padStart(4, "0");
  const clock = { h: hour % 12 === 0 ? 12 : hour % 12, H: hour, m: minute, s: second }[f];
  return clock === undefined ? p : n === 1 ? String(clock) : pad(clock);
}

/** A date as the control shows it. */
function shownAs(day: Day, format: string, names: DateNames): string {
  return piecesOf(format)
    .map((p) => shownPiece(p, day, names))
    .join("");
}

const daysIn = (y: number, m: number): number => new Date(Date.UTC(y, m, 0)).getUTCDate();
const yearOf = (digits: string): number | null =>
  digits.length === 4 ? Number(digits) : digits.length <= 2 ? 2000 + Number(digits) : null;

/** The month a word names, by its whole name or its first three letters or more; 0 for none. */
function monthNamed(word: string, names: DateNames): number {
  const w = word.toLowerCase();
  const all = [names.months, names.short, ENGLISH.months];
  for (const list of all) {
    const k = list.findIndex(
      (m) =>
        m.toLowerCase().replace(/\.$/u, "") === w ||
        (w.length >= 3 && m.toLowerCase().startsWith(w)),
    );
    if (k >= 0) return k + 1;
  }
  return 0;
}

const isDayName = (word: string, names: DateNames): boolean =>
  [...names.days, ...names.shortDays, ...ENGLISH.days].some((d) =>
    d.toLowerCase().startsWith(word.toLowerCase()),
  ) && word.length >= 3;

/** A word a date may hold beside its numbers: an ordinal's ending, "of", a weekday, am or pm. */
const spare = (word: string, before: string, names: DateNames): boolean =>
  (/^(st|nd|rd|th)$/iu.test(word) && /^\d+$/u.test(before)) ||
  /^(of|am|pm)$/iu.test(word) ||
  isDayName(word, names);

/** The numbers and the named month a date's words hold; null when a word is no part of a date. */
function wordsOf(text: string, names: DateNames): { month: number; numbers: string[] } | null {
  const parts = text.match(/\p{L}+|\d+/gu) ?? [];
  let month = 0;
  const numbers: string[] = [];
  for (const [k, p] of parts.entries()) {
    if (/^\d+$/u.test(p)) numbers.push(p);
    else if (month === 0 && monthNamed(p, names) > 0) month = monthNamed(p, names);
    else if (!spare(p, parts[k - 1] ?? "", names)) return null;
  }
  return { month, numbers };
}

const dayOf = (y: number | null, m: number, d: number): Day | null =>
  y === null || m < 1 || m > 12 || d < 1 || d > daysIn(y, m) ? null : { y, m, d };

type Field = "d" | "M" | "y";
/** The order of the format's day, month and year; a weekday's name is no day. */
function fieldsOf(format: string): Field[] {
  const out: Field[] = [];
  for (const p of piecesOf(format)) {
    const f = p[0];
    if ((f === "d" && p.length <= 2) || f === "M" || f === "y") if (!out.includes(f)) out.push(f);
  }
  return out;
}

/** The day, month and year words name, read in the format's order where only numbers give them; null for none. */
function readDay(text: string, format: string, names: DateNames): Day | null {
  const words = wordsOf(text, names);
  if (words === null) return null;
  const { month, numbers } = words;
  const order: readonly Field[] =
    numbers[0]?.length === 4 && month === 0
      ? ["y", "M", "d"]
      : fieldsOf(format).filter((f) => !(f === "M" && month > 0));
  // A time the format shows follows the date: a picked date's is midnight, which the shown text then checks.
  const timed = /[hHs]/u.test(format.replaceAll(/'[^']*'/gu, ""));
  if (numbers.length < order.length || (numbers.length > order.length && !timed)) return null;
  const date = numbers.slice(0, order.length);
  const got = new Map(order.map((f, k) => [f, date[k] ?? ""]));
  // A year of four digits is the year wherever it stands ("January 22, 2027" in a d MMMM yyyy field).
  const four = date.filter((n) => n.length === 4);
  if (month > 0 && four.length === 1) {
    got.set("y", four[0] ?? "");
    got.set("d", date.find((n) => n !== four[0]) ?? "1");
  }
  const m = month > 0 ? month : Number(got.get("M") ?? "1");
  return dayOf(yearOf(got.get("y") ?? ""), m, Number(got.get("d") ?? "1"));
}

/**
 * The date `text` names, as a save writes it into the control: the stored date (w:fullDate) and the text the control
 * shows in its format. null when the words name no date.
 */
export function dateOf(
  text: string,
  control: { readonly format: string; readonly lid: string | null },
): { readonly full: string; readonly shown: string } | null {
  const names = dateNames(control.lid);
  // Word reads D and Y as d and y; M is a month, and m a minute.
  const format = control.format.replaceAll(/'[^']*'|[DY]/gu, (x) => (x.length === 1 ? x.toLowerCase() : x));
  const day = readDay(text, format, names);
  if (day === null) return null;
  return {
    full: `${String(day.y).padStart(4, "0")}-${pad(day.m)}-${pad(day.d)}T00:00:00Z`,
    shown: shownAs(day, format, names),
  };
}

const ISO = /^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2})(?::(\d{2})(?:\.\d+)?)?)?$/u;

/** "2027-04-03" or "2027-04-03T14:30:00" as a field of this format shows it, or null where it names no day. */
export function shownDate(iso: string, format: string, lid: string | null): { readonly full: string; readonly shown: string } | null {
  const [, y, m, d, h, min, s] = ISO.exec(iso) ?? [];
  const day = dayOf(y === undefined ? null : Number(y), Number(m), Number(d));
  const time = [Number(h ?? 0), Number(min ?? 0), Number(s ?? 0)] as const;
  if (day === null || time[0] > 23 || time[1] > 59 || time[2] > 59) return null;
  const clock = time.map(pad).join(":");
  return { full: `${iso.slice(0, 10)}T${clock}Z`, shown: shownAs({ ...day, time }, format, dateNames(lid)) };
}
