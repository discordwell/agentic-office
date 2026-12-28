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
  /** The code of the country's short date, which the built-in format 14 stands for. */
  readonly shortDate: string;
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
};

/** The habits with the names of English, which a code tagged [$-409] keeps in every country. */
export const inEnglish = (h: Habits): Habits => ({ ...h, months: MONTHS, shortMonths: short(MONTHS), days: DAYS, shortDays: short(DAYS) });
