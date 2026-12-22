// A printed date taken apart: a day, a month and a year in the order printed, by an English month's name or in figures.
// Which of two figures is the day is said by the figures where one is over 12, else by its column (column.ts).
import { serialOfDate } from "../../workbook/serial.ts";

export interface Day {
  readonly year: number;
  /** The two figures of a date printed in figures alone, in their order; `month` null then. */
  readonly pair: readonly [number, number];
  /** The month its name gives, 1 to 12; null for one in figures, but where its order is the year's first or a dot's. */
  readonly month: number | null;
  readonly day: number | null;
  /** Its format, "D" and "M" to be filled: the day's and the month's digits are the column's. */
  readonly form: string;
  /** Printed with a leading zero in its day or its month. */
  readonly zero: boolean;
  /** The month's name is printed whole; null for "May", whose whole is its short form, or for figures. */
  readonly whole: boolean | null;
  /** The day of the week it names, 0 for Sunday; null for none. */
  readonly weekday: number | null;
}

const MONTHS = ["january", "february", "march", "april", "may", "june", "july", "august", "september", "october", "november", "december"];
const DAYS = ["sunday", "monday", "tuesday", "wednesday", "thursday", "friday", "saturday"];

const monthOf = (name: string): number => {
  const n = name.toLowerCase().replace(/\.$/u, "");
  const k = MONTHS.findIndex((m) => m === n || m.slice(0, 3) === n || (m === "september" && n === "sept"));
  return k + 1;
};
const weekdayOf = (name: string): number => {
  const n = name.toLowerCase();
  return DAYS.findIndex((d) => d === n || d.slice(0, 3) === n || (d.length > 6 && d.slice(0, 4) === n));
};

/** A year printed in two digits as Excel reads it: 00 to 29 in this century, 30 to 99 in the last. */
const yearOf = (y: string): number => (y.length === 4 ? Number(y) : Number(y) + (Number(y) < 30 ? 2000 : 1900));
const yearForm = (y: string): string => (y.length === 4 ? "yyyy" : "yy");

const WEEKDAY = /^(?<week>[A-Za-z]{3,9})(?<stop>,? )(?=\d|[A-Za-z]{3,9}\.? \d)/u;
const DAY_FIRST = /^(?<day>\d{1,2})(?:st|nd|rd|th)?(?<a>[ -])(?<month>[A-Za-z]{3,9}\.?)(?<b>,? |-)(?<year>\d{4}|\d{2})$/u;
const MONTH_FIRST = /^(?<month>[A-Za-z]{3,9}\.?) (?<day>\d{1,2})(?:st|nd|rd|th)?(?<b>,? )(?<year>\d{4})$/u;
/** Dots or hyphens round a year of two digits part a version's or a clause's numbers as often. */
const FIGURES = /^(?<one>\d{1,2})(?<mark>[/.-])(?<two>\d{1,2})\k<mark>(?<year>\d{4}|(?<=\/)\d{2})$/u;
const YEAR_FIRST = /^(?<year>\d{4})(?<mark>[/.-])(?<two>\d{2})\k<mark>(?<one>\d{2})$/u;

type Groups = Readonly<Record<string, string | undefined>>;

/** A date with its month's name. */
function named(g: Groups, form: (month: string) => string, weekday: number | null, week: string): Day | null {
  const name = g["month"] ?? "";
  const month = monthOf(name);
  const day = Number(g["day"]);
  if (month === 0) return null;
  const whole = month === 5 ? null : name.replace(/\.$/u, "").length > 4 || /^ju(?:ne|ly)$/iu.test(name);
  return {
    year: yearOf(g["year"] ?? ""),
    pair: [day, month],
    month,
    day,
    form: `${week}${form(name.endsWith(".") ? 'MMM"."' : "MMM")}`,
    zero: (g["day"] ?? "").startsWith("0"),
    whole,
    weekday,
  };
}

/** A date in figures alone. */
function inFigures(g: Groups, yearFirst: boolean): Day {
  const [one, two] = [Number(g["one"]), Number(g["two"])];
  const mark = g["mark"] ?? "/";
  // A year printed first is followed by its month, and figures parted by dots start with the day.
  const known = yearFirst || mark === ".";
  return {
    year: yearOf(g["year"] ?? ""),
    pair: [one, two],
    month: known ? two : null,
    day: known ? one : null,
    form: yearFirst ? `yyyy${mark}M${mark}D` : `1${mark}2${mark}${yearForm(g["year"] ?? "")}`,
    zero: [g["one"], g["two"]].some((n) => n?.startsWith("0") === true),
    whole: null,
    weekday: null,
  };
}

/** A cell's words as a date; null for any other words, a day with no year among them. */
export function dayOf(words: string): Day | null {
  const text = words.replace(/\s+/gu, " ").trim();
  const led = WEEKDAY.exec(text)?.groups;
  const weekday = led === undefined ? -1 : weekdayOf(led["week"] ?? "");
  const rest = weekday < 0 ? text : text.slice((led?.["week"]?.length ?? 0) + (led?.["stop"]?.length ?? 0));
  const week = weekday < 0 ? "" : `${(led?.["week"] ?? "").length > 4 ? "dddd" : "ddd"}${led?.["stop"] ?? ""}`;
  const at = weekday < 0 ? null : weekday;
  const dayFirst = DAY_FIRST.exec(rest)?.groups;
  if (dayFirst !== undefined)
    return named(dayFirst, (m) => `D${dayFirst["a"]}${m}${dayFirst["b"]}${yearForm(dayFirst["year"] ?? "")}`, at, week);
  const monthFirst = MONTH_FIRST.exec(rest)?.groups;
  if (monthFirst !== undefined) return named(monthFirst, (m) => `${m} D${monthFirst["b"]}yyyy`, at, week);
  const yearFirst = YEAR_FIRST.exec(rest)?.groups;
  if (yearFirst !== undefined && at === null) return inFigures(yearFirst, true);
  const figures = FIGURES.exec(rest)?.groups;
  return figures === undefined || at !== null ? null : inFigures(figures, false);
}

/** A day's Excel serial, or null for a day no calendar has. */
export const serialOf = (year: number, month: number, day: number): number | null =>
  serialOfDate(`${String(year).padStart(4, "0")}-${String(month).padStart(2, "0")}-${String(day).padStart(2, "0")}`);
