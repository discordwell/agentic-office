// Excel's reading of a text as a time, a date or a number, as an Excel set to a US English region reads it: what
// TIMEVALUE, DATEVALUE and VALUE give, and what arithmetic gives for a text it is handed. IronCalc 0.9.1 reads text
// by rules of its own (it takes "7:00pm" for 19:00, where Excel reads no time without a space before pm, and its
// DATEVALUE reads no month name), so readings.ts hands the engine these readings in its place. The forms are those
// Excel 16.115 for Mac gave in contracts/fixtures/sheet/excel-text-readings.tsv; a shape that table does not settle
// reads as unknown, and its cell is left for Excel to work out.

import { inUnitedStates, type Region } from "./region.ts";

export type ReadAs = "time" | "date" | "value" | "number";
export type Reading =
  | { readonly kind: "number"; readonly n: number }
  | { readonly kind: "error" }
  | { readonly kind: "unknown" };
export interface ReadContext {
  /** The year of a date written without one: Excel takes the current year. */
  readonly year: number;
  readonly date1904: boolean;
  /** Whose habits a text is read by; none for those of the United States. */
  readonly region?: Region | null;
}

/** A plain number, or a day serial and a time of day, each as written or not. */
type Parsed =
  | { readonly form: "number"; readonly n: number }
  | { readonly form: "moment"; readonly day: number | null; readonly time: number | null };
type Parse = Parsed | "error" | "unknown";
/** A date's serial or a time's fraction of a day; null where the text is no such part. */
type Part = number | "error" | "unknown" | null;

const ERROR: Reading = { kind: "error" };
const UNKNOWN: Reading = { kind: "unknown" };
const DAY_MS = 86_400_000;

// Thousands: groups of three between commas, and three or more after the last: "1,2345" is 12345, "12,34" no number.
const DIGITS = String.raw`(?:\d{1,3}(?:,\d{3})*,\d{3,}|\d+)(?:\.\d*)?|\.\d+`;
const NUMBER = new RegExp(
  String.raw`^([-+])?([$€]\s*)?([-+])?(${DIGITS})([eE][-+]?\d+)?(\s*%)?(\s+€)?$`,
  "u",
);
const ACCOUNTING = new RegExp(String.raw`^\(([$€])?(${DIGITS})\)$`, "u");
const FRACTION = /^([-+])?(\d+) +(\d+)\/(\d+)$/u;
const CLOCK = /^(\d+):(\d{0,2})(?::(\d{1,2})(\.\d+)?)?(?:\s+([ap])m?)?$/iu;
const HOUR = /^(\d{1,2})\s+([ap])m?$/iu;
export const MONTH =
  "jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sep(?:t|tember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?";
const NUMERIC_DATE = /^(\d+)([/-])(\d+)(?:\2(\d+))?$/u;
const DOTTED_DATE = /^\d+\.\d+\.\d+$/u;
const DAY_MONTH = new RegExp(String.raw`^(\d{1,2})([ -])(${MONTH})(?:\2(\d{2}|\d{4}))?$`, "iu");
const MONTH_DAY_YEAR = new RegExp(String.raw`^(${MONTH}) (\d{1,2}), (\d{2}|\d{4})$`, "iu");
const MONTH_DAY_NO_COMMA = new RegExp(String.raw`^(${MONTH}) \d{1,2} \d{4}$`, "iu");
const MONTH_YEAR = new RegExp(String.raw`^(${MONTH})[ -](\d{4})$`, "iu");
const MONTH_DAY = new RegExp(String.raw`^(${MONTH})[ -](\d{1,2})$`, "iu");
const MONTHS = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"];

/** Shapes the tables show Excel reads as no number: digit groups apart, a sign or a $ after, a leading colon, 7.30 pm. */
const NOT_READ = [
  /^\d+(?:\s+\d+)+$/u,
  /\d[-+$]$/u,
  /^:/u,
  /^\d+\.\d+\s+[ap]m?$/iu,
  /^[-+$€(]*[\d.,]+[)%]*$/u,
];
/** Words and signs Excel's forms are made of: a text of only these that no form reads may be one Excel reads. */
const WORDS = new RegExp(String.raw`\b(?:${MONTH}|[ap]m?)\b`, "giu");
const SIGNS = /^[\d\s/\-.,:$€%()+]*$/u;

const monthOf = (name: string): number => MONTHS.indexOf(name.slice(0, 3).toLowerCase()) + 1;
const twoDigitYear = (y: string): number =>
  y.length <= 2 ? (Number(y) < 30 ? 2000 : 1900) + Number(y) : Number(y);

/** Days in the month; Excel counts 29 February 1900, which never was. */
function daysIn(year: number, month: number): number {
  if (year === 1900 && month === 2) return 29;
  return new Date(Date.UTC(year, month, 0)).getUTCDate();
}

/** The serial of a calendar date: before 1900 or no such day is no date; a 1904 workbook's day is not settled here. */
function serialOf(year: number, month: number, day: number, cx: ReadContext): Part {
  if (year < 1900 || year > 9999 || month < 1 || month > 12) return "error";
  if (day < 1 || day > daysIn(year, month)) return "error";
  if (cx.date1904) return "unknown";
  if (year === 1900 && month === 2 && day === 29) return 60;
  const days = (Date.UTC(year, month - 1, day) - Date.UTC(1899, 11, 30)) / DAY_MS;
  return days < 61 ? days - 1 : days;
}

function numberOf(t: string): Parse | null {
  const n = NUMBER.exec(t);
  if (n !== null) {
    if (n[1] !== undefined && n[3] !== undefined) return "unknown";
    if (n[2] !== undefined && n[7] !== undefined) return "unknown";
    const sign = (n[1] ?? n[3]) === "-" ? -1 : 1;
    const digits = Number(`${(n[4] ?? "").replaceAll(",", "")}${n[5] ?? ""}`);
    const v = (sign * digits) / (n[6] === undefined ? 1 : 100);
    // A number past what a double holds, 1e400, is no number to Excel.
    return Number.isFinite(v) ? { form: "number", n: v } : "error";
  }
  const a = ACCOUNTING.exec(t);
  if (a !== null) return { form: "number", n: -Number((a[2] ?? "").replaceAll(",", "")) };
  const f = FRACTION.exec(t);
  if (f === null) return null;
  // "1 3/2" is 2.5.
  const [num, den] = [Number(f[3]), Number(f[4])];
  if (den === 0) return "unknown";
  return { form: "number", n: (f[1] === "-" ? -1 : 1) * (Number(f[2]) + num / den) };
}

/**
 * A time of day as a fraction of a day; past 24 hours it counts on, as "25:00" does, to 9999 hours. Minutes run to 99
 * ("7:99" is 8:39) and seconds to 60; with am or pm the hour is 0 to 12.
 */
function clockOf(t: string): Part {
  const c = CLOCK.exec(t);
  const h = c === null ? HOUR.exec(t) : null;
  if (c === null && h === null) return null;
  const [hours, minutes, seconds] = [
    Number(c?.[1] ?? h?.[1]),
    Number(c?.[2] ?? 0),
    Number(c?.[3] ?? 0),
  ];
  const half = (c?.[5] ?? h?.[2])?.toLowerCase();
  if (hours > 9999 || (half !== undefined && hours > 12)) return "error";
  if (seconds > 60 || (half !== undefined && minutes > 59)) return "unknown";
  const hour = half === undefined ? hours : (hours % 12) + (half === "p" ? 12 : 0);
  return (hour * 3600 + minutes * 60 + seconds + Number(c?.[4] ?? 0)) / 86_400;
}

function numericDate(t: string, cx: ReadContext): Part {
  if (DOTTED_DATE.test(t)) return "error";
  const m = NUMERIC_DATE.exec(t);
  if (m === null) return null;
  const [a = "", b = "", c] = [m[1], m[3], m[4]];
  if (c === undefined) {
    if (a.length > 2 || Number(a) > 12) return "unknown";
    return dayOrYear(Number(a), b, cx);
  }
  if (a.length === 4) return b.length > 2 || c.length > 2 ? "unknown" : serialOf(+a, +b, +c, cx);
  if (a.length > 2 || b.length > 2 || (c.length !== 2 && c.length !== 4)) return "unknown";
  return serialOf(twoDigitYear(c), Number(a), Number(b), cx);
}

function namedDate(t: string, cx: ReadContext): Part {
  if (MONTH_DAY_NO_COMMA.test(t)) return "error";
  const dm = DAY_MONTH.exec(t);
  if (dm !== null)
    return serialOf(
      dm[4] === undefined ? cx.year : twoDigitYear(dm[4]),
      monthOf(dm[3] ?? ""),
      +(dm[1] ?? 0),
      cx,
    );
  const mdy = MONTH_DAY_YEAR.exec(t);
  if (mdy !== null)
    return serialOf(twoDigitYear(mdy[3] ?? ""), monthOf(mdy[1] ?? ""), +(mdy[2] ?? 0), cx);
  const my = MONTH_YEAR.exec(t);
  if (my !== null) return serialOf(Number(my[2]), monthOf(my[1] ?? ""), 1, cx);
  const md = MONTH_DAY.exec(t);
  return md === null ? null : dayOrYear(monthOf(md[1] ?? ""), md[2] ?? "", cx);
}

/**
 * A month and a number after it: a day of this year where it can be one ("1/2", "Dec-26"), else a year whose first
 * day of the month it is ("12/45" and "Dec-45" are December 1945, "1/2026" January 2026, "1/0" January 2000).
 */
function dayOrYear(month: number, n: string, cx: ReadContext): Part {
  const v = Number(n);
  if (n.length <= 2 && v >= 1 && v <= daysIn(cx.year, month))
    return serialOf(cx.year, month, v, cx);
  if ((v === 0 || v >= 32) && n.length !== 3) return serialOf(twoDigitYear(n), month, 1, cx);
  return "unknown";
}

const dateOf = (t: string, cx: ReadContext): Part => numericDate(t, cx) ?? namedDate(t, cx);

function joined(day: Part, time: Part): Parse | null {
  if (day === null && time === null) return null;
  if (day === "unknown" || time === "unknown") return "unknown";
  if (day === "error" || time === "error") return "error";
  return { form: "moment", day, time };
}

/** A day and a time of day: either alone, or a date, spaces, and a time. */
function momentOf(t: string, cx: ReadContext): Parse | null {
  const one = joined(null, clockOf(t)) ?? joined(dateOf(t, cx), null);
  if (one !== null) return one;
  for (const m of t.matchAll(/\s+/gu)) {
    const day = dateOf(t.slice(0, m.index), cx);
    const time = day === null ? null : clockOf(t.slice(m.index + m[0].length));
    if (day !== null && time !== null) return joined(day, time);
  }
  return null;
}

/** A text no form reads: an error, unless it is made only of the words and signs Excel's forms are made of. */
function unread(t: string): Parse {
  if (NOT_READ.some((re) => re.test(t))) return "error";
  return SIGNS.test(t.replace(WORDS, "")) ? "unknown" : "error";
}

function parse(t: string, cx: ReadContext): Parse {
  // Excel takes off the 7-bit space only: a no-break space, as a pasted web page's number ends in, makes it no number.
  if (!/\d/u.test(t) || t.includes("\u00a0")) return "error";
  return numberOf(t) ?? momentOf(t, cx) ?? unread(t);
}

/** A text by the habits of a region: as the United States write what it reads there, and in words an error or not settled. */
function parseIn(t: string, region: Region, cx: ReadContext): Parse {
  // A no-break space is what some countries part the thousands with, and no space to Excel anywhere else.
  if (!/\d/u.test(t) || (t.includes("\u00a0") && region.group !== " ")) return "error";
  const us = inUnitedStates(t, region, cx.year);
  if (us !== null) return parse(us, cx);
  const words = t.toLowerCase().replace(/\p{L}+/gu, (w) => (region.months.has(w) || /^[ap]m?$/u.test(w) ? "" : w));
  return SIGNS.test(words.replace(WORDS, "")) ? "unknown" : "error";
}

/** What a text is, typed into a cell: a number, a day or a time; "error" for words, "unknown" where that is not settled. */
export const textForm = (text: string, cx: ReadContext): Parse => (cx.region == null ? parse(text, cx) : parseIn(text, cx.region, cx));

/** How Excel reads `text` as `as`, by the habits of the region given, or of the United States. */
export function readText(text: string, as: ReadAs, cx: ReadContext): Reading {
  const own = text.replace(/^[^\S\u00a0]+|[^\S\u00a0]+$/gu, "");
  const p = cx.region == null ? parse(own, cx) : parseIn(own, cx.region, cx);
  if (p === "error") return ERROR;
  if (p === "unknown") return UNKNOWN;
  if (p.form === "number")
    return as === "time" || as === "date" ? ERROR : { kind: "number", n: p.n };
  // Arithmetic reads a plain number with spaces about it, and no date or time after a leading space.
  if (as === "number" && /^\s/u.test(text)) return ERROR;
  // A time past 24 hours carries its whole days into the date: "25:00" is day 1 and 1:00.
  const time = p.time ?? 0;
  const days = Math.floor(time);
  if (as === "time") return { kind: "number", n: time - days };
  const day = (p.day ?? 0) + days;
  return { kind: "number", n: as === "date" ? day : day + (time - days) };
}
