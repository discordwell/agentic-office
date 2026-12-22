// A sent value as the core reads it: a string that starts with "=" is a formula, {text} is text even with a
// leading "=" or zeros, {date} is a serial in the workbook's own date system, and null clears the value and keeps
// the class. Text that reads as one en-US number becomes that number only where the column is a number column
// (number_from_text).
import type { ValueInput } from "@agentic-office/types";

export type SentValue =
  | { readonly kind: "empty" }
  /** format: the form the number was typed in, which a cell whose format is General takes. */
  | { readonly kind: "number"; readonly n: number; readonly format?: string }
  | { readonly kind: "text"; readonly s: string; readonly explicit: boolean }
  | { readonly kind: "bool"; readonly b: boolean }
  | { readonly kind: "date"; readonly n: number; readonly time: boolean }
  | { readonly kind: "formula"; readonly text: string };

export type ReadValue =
  | { readonly ok: true; readonly value: SentValue }
  | { readonly ok: false; readonly problem: string };

const DAY_MS = 86_400_000;
const DATE = /^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2})(?::(\d{2}))?)?$/u;

/**
 * "2027-04-01" or "2027-04-01T09:30" as a serial. 1904: days since 1904-01-01, which is 0. 1900: serial 1 is
 * 1900-01-01 and serial 60 is Excel's 29 February 1900, so a date from 1900-03-01 on is its days since 1899-12-30.
 */
export function dateSerial(text: string, date1904: boolean): number | null {
  const at = calendarOf(text);
  if (at === null) return null;
  if (date1904) {
    const days = (at.day - Date.UTC(1904, 0, 1)) / DAY_MS;
    return days < 0 ? null : days + at.time;
  }
  const days = (at.day - Date.UTC(1899, 11, 30)) / DAY_MS;
  if (days >= 61) return days + at.time;
  return days < 2 ? null : days - 1 + at.time;
}

/** The date's midnight in UTC milliseconds and its time as a fraction of a day; null for no such date or time. */
function calendarOf(text: string): { readonly day: number; readonly time: number } | null {
  const m = DATE.exec(text.trim());
  if (m === null) return null;
  const [y = 0, mo = 1, d = 1, h = 0, mi = 0, s = 0] = m
    .slice(1)
    .map((x) => (x === undefined ? 0 : Number(x)));
  const day = Date.UTC(y, mo - 1, d);
  const back = new Date(day);
  const real = back.getUTCFullYear() === y && back.getUTCMonth() === mo - 1 && back.getUTCDate() === d;
  return real && h <= 23 && mi <= 59 && s <= 59
    ? { day, time: (h * 3600 + mi * 60 + s) / 86_400 }
    : null;
}

export function readValue(v: ValueInput, date1904: boolean): ReadValue {
  if (v === null) return { ok: true, value: { kind: "empty" } };
  if (typeof v === "number")
    return Number.isFinite(v)
      ? { ok: true, value: { kind: "number", n: v } }
      : { ok: false, problem: "a number must be finite" };
  if (typeof v === "boolean") return { ok: true, value: { kind: "bool", b: v } };
  if (typeof v === "string")
    return {
      ok: true,
      value:
        v.startsWith("=") && v.length > 1
          ? { kind: "formula", text: v }
          : { kind: "text", s: v, explicit: false },
    };
  if ("text" in v) return { ok: true, value: { kind: "text", s: v.text, explicit: true } };
  if ("number" in v)
    return Number.isFinite(v.number)
      ? { ok: true, value: { kind: "number", n: v.number, format: v.format } }
      : { ok: false, problem: "a number must be finite" };
  const n = dateSerial(v.date, date1904);
  if (n !== null) return { ok: true, value: { kind: "date", n, time: v.date.includes("T") } };
  const problem =
    calendarOf(v.date) === null
      ? `"${v.date}" is no date, written 2027-04-01 or 2027-04-01T09:30`
      : `${v.date.replace("T", " ")} is before ${date1904 ? "1904-01-01" : "1900-01-01"}, the first day this workbook holds`;
  return { ok: false, problem };
}

const EN_NUMBER = /^[-+]?(?:\$)?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?$|^[-+]?(?:\$)?\.\d+$/u;

/** Text that reads as one en-US number: "431,000", "-12.5", "$1,200". Null otherwise. */
export function numberFromText(s: string): number | null {
  const t = s.trim();
  if (!EN_NUMBER.test(t)) return null;
  const n = Number(t.replace(/[$,]/gu, ""));
  return Number.isFinite(n) ? n : null;
}
