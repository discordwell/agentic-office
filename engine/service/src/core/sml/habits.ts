// What a country's Excel shows of a number format: the signs of a number, the sign between a date's numbers, the names
// of months and days, and TRUE and FALSE. A file states none of it: its codes are those of the United States, and the
// Excel that opens it shows them by the habits of the system it runs on.
export interface Habits {
  readonly decimal: string;
  /** What parts the thousands, as it is shown. */
  readonly thousands: string;
  readonly between: string;
  readonly months: readonly string[];
  readonly shortMonths: readonly string[];
  /** From Sunday. */
  readonly days: readonly string[];
  readonly shortDays: readonly string[];
  readonly truths: readonly [yes: string, no: string];
  /** The codes of the country's short date, which the built-in format 14 stands for, of a time beside it, as in 22, and of its long date and time, [$-F800] and [$-F400]. */
  readonly shortDate: string;
  readonly shortTime: string;
  readonly longDate: string;
  readonly longTime: string;
}

const MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
const DAYS = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
const short = (names: readonly string[]): string[] => names.map((n) => n.slice(0, 3));

export const AMERICAN_HABITS: Habits = {
  decimal: ".",
  thousands: ",",
  between: "/",
  months: MONTHS,
  shortMonths: short(MONTHS),
  days: DAYS,
  shortDays: short(DAYS),
  truths: ["TRUE", "FALSE"],
  shortDate: "m/d/yyyy",
  shortTime: "h:mm",
  longDate: "dddd, mmmm d, yyyy",
  longTime: "h:mm:ss AM/PM",
};

/** The names of months and days in a language, as its Excel writes them. */
export function namesIn(tag: string): Pick<Habits, "months" | "shortMonths" | "days" | "shortDays"> {
  const say = (o: Intl.DateTimeFormatOptions) => {
    const f = new Intl.DateTimeFormat(tag, { ...o, numberingSystem: "latn", calendar: "gregory", timeZone: "UTC" });
    return (at: number): string => f.format(at).replace(/\.$/u, "");
  };
  const months = (width: "long" | "short"): string[] => Array.from({ length: 12 }, (_, k) => say({ month: width })(Date.UTC(2027, k, 1)));
  // 3 January 2027 is a Sunday.
  const days = (width: "long" | "short"): string[] => Array.from({ length: 7 }, (_, k) => say({ weekday: width })(Date.UTC(2027, 0, 3 + k)));
  const own = SHORT[tag.split("-")[0] ?? ""];
  return { months: months("long"), shortMonths: months("short").map((n, k) => own?.[k] ?? n), days: days("long"), shortDays: days("short") };
}
/** Short names of months as Excel writes them in a language, where the Unicode data has others, by the month from 0. */
const SHORT: Readonly<Record<string, Readonly<Record<number, string>>>> = { de: { 2: "Mrz" } };

/** The languages that a code's tag names, [$-407], by the number Windows has for each: its last two digits, and a few whole. */
const LANGUAGES: Readonly<Record<string, string>> = {
  "01": "ar", "02": "bg", "03": "ca", "04": "zh", "05": "cs", "06": "da", "07": "de", "08": "el", "0A": "es", "0B": "fi", "0C": "fr", "0D": "he",
  "0E": "hu", "10": "it", "11": "ja", "12": "ko", "13": "nl", "14": "nb", "15": "pl", "16": "pt", "18": "ro", "19": "ru", "1A": "hr", "1B": "sk",
  "1D": "sv", "1E": "th", "1F": "tr", "21": "id", "22": "uk", "24": "sl", "25": "et", "26": "lv", "27": "lt", "2A": "vi",
};
const TAG = /\[\$[^\]]*-([0-9A-F]{1,8})\]/iu;
const named = new Map<string, Pick<Habits, "months" | "shortMonths" | "days" | "shortDays">>();

/** The habits with the names of the language that a code's tag names, which it keeps in every country. */
export function tagged(h: Habits, code: string): Habits {
  const number = TAG.exec(code)?.[1]?.toUpperCase().padStart(2, "0").slice(-2);
  if (number === undefined) return h;
  if (number === "09") return { ...h, months: MONTHS, shortMonths: short(MONTHS), days: DAYS, shortDays: short(DAYS) };
  const language = LANGUAGES[number];
  if (language === undefined) return h;
  const names = named.get(language) ?? namesIn(language);
  named.set(language, names);
  return { ...h, ...names };
}
