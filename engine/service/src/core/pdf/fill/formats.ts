// A text field's value by its format: exactly one reading is stored as Acrobat's keystroke script would leave it on
// commit, which PDF.js's AF code takes; two readings, or none, are refused with the readings or an example. A viewer
// that runs no form script (Apple Preview) shows the stored text, so it is stored as close to what the format shows
// as the format's scripts still read: numbers rounded to the format's decimals, which they keep, with its decimal
// mark (a currency sign or group mark would read as no number); dates and times in the pattern; ZIP codes, phone and
// social security numbers in their mask, or as digits when the mask is longer than /MaxLen; a mask's separators put
// in. A script format is not checked.
import type { FieldFormat, PdfRepairRule } from "@agentic-office/contracts";
import { byPattern, hasTime, readDate, readTime, writePattern, type DateValue } from "./dates.ts";
import {
  hundredfold,
  hundredth,
  marksOf,
  readNumber,
  roundedTo,
  storedNumber,
  unambiguous,
  type Digits,
} from "./numbers.ts";

export type FormatRead =
  | { readonly ok: true; readonly stored: string; readonly rule: PdfRepairRule | null }
  | {
      readonly ok: false;
      /** Each reading as a value to send that reads one way only, for the refusal's corrected calls. */
      readonly readings: readonly string[];
      /** The format as a person reads it, and a value it takes. */
      readonly format: string;
      readonly example: string;
    };

const applied = (stored: string, sent: string): FormatRead => ({
  ok: true,
  stored,
  rule: stored === sent ? null : "format_applied",
});

const SPECIAL = {
  zip: { mask: "99999", words: "a ZIP code", example: "97301" },
  zip4: { mask: "99999-9999", words: "a ZIP+4 code", example: "97301-1234" },
  phone: { mask: "(999) 999-9999", words: "a phone number", example: "(503) 555-0142" },
  ssn: { mask: "999-99-9999", words: "a social security number", example: "123-45-6789" },
} as const;

/** A character a mask position takes: 9 a digit, A a letter, O a letter or digit, X anything. */
function takes(mask: string, ch: string): boolean {
  if (mask === "9") return /\d/u.test(ch);
  if (mask === "A") return /\p{L}/u.test(ch);
  if (mask === "O") return /[\p{L}\d]/u.test(ch);
  return mask === "X" || mask === ch;
}

const fits = (value: string, mask: string): boolean =>
  value.length === mask.length && Array.from(mask).every((m, i) => takes(m, value[i] ?? ""));

/** The mask's own positions, its separators left out, as PDF.js's AFSpecial_KeystrokeEx reads it first. */
const simplified = (mask: string): string => mask.replace(/[^9AOX]/gu, "");

/** The value with the mask's separators put in, when its characters fill the mask's positions. */
function masked(value: string, mask: string): string | null {
  if (!fits(value, simplified(mask))) return null;
  let at = 0;
  return Array.from(mask)
    .map((m) => (/[9AOX]/u.test(m) ? (value[at++] ?? "") : m))
    .join("");
}

function maskValue(sent: string, mask: string): FormatRead {
  const text = sent.trim();
  const fail: FormatRead = {
    ok: false,
    readings: [],
    format: `the mask ${mask}`,
    example: mask.replace(/9/gu, "1").replace(/[AOX]/gu, "A"),
  };
  if (fits(text, mask))
    return { ok: true, stored: text, rule: text === sent ? null : "mask_applied" };
  const bare = masked(text, mask) ?? masked(text.replace(/[^\p{L}\d]/gu, ""), mask);
  return bare === null ? fail : { ok: true, stored: bare, rule: "mask_applied" };
}

/** The digits in the mask they fill, as AFSpecial_Format shows them; the digits alone when `room` is too short. */
function specialValue(sent: string, f: keyof typeof SPECIAL, room: number | null): FormatRead {
  const s = SPECIAL[f];
  const text = sent.trim();
  const d = text.replace(/\D/gu, "");
  const masks = f === "phone" ? [s.mask, "999-9999"] : [s.mask];
  const mask = masks.find((m) => d.length === simplified(m).length);
  if (mask === undefined || /[\p{L}]/u.test(text))
    return { ok: false, readings: [], format: s.words, example: s.example };
  const shown = masked(d, mask) ?? d;
  return applied(room !== null && shown.length > room ? d : shown, sent);
}

function numberValue(sent: string, f: Extract<FieldFormat, { f: "number" }>): FormatRead {
  const { point } = marksOf(f.separators);
  const read = readNumber(sent, f.separators, f.currency);
  const store = (n: Digits): string => storedNumber(roundedTo(n, f.decimals), f.decimals, point);
  const example = storedNumber({ negative: false, whole: "1240", fraction: "" }, f.decimals, point);
  if (read.ok) return applied(store(read.n), sent);
  return {
    ok: false,
    readings: read.readings.map((n) => unambiguous(n, point)),
    format: "a number",
    example,
  };
}

/** "50%" is the fraction 0.5. With no % sign a number reads two ways: n percent, or n stored as the fraction. */
function percentValue(sent: string, decimals: number): FormatRead {
  const text = sent.trim();
  const pct = text.endsWith("%");
  const read = readNumber(pct ? text.slice(0, -1) : text, 0, null);
  const example = "50%";
  const format = `a percent with ${decimals} decimals`;
  if (!read.ok)
    return {
      ok: false,
      readings: read.readings.map((n) => `${unambiguous(n, ".")}%`),
      format,
      example,
    };
  const asPercent = storedNumber(hundredth(read.n), 0, ".");
  if (pct) return applied(asPercent, sent);
  const asStored = storedNumber(read.n, 0, ".");
  if (asPercent === asStored) return applied(asStored, sent);
  const readings = [`${unambiguous(read.n, ".")}%`, `${unambiguous(hundredfold(read.n), ".")}%`];
  return { ok: false, readings, format, example };
}

function dateValue(sent: string, pattern: string): FormatRead {
  const fail = (readings: readonly DateValue[]): FormatRead => ({
    ok: false,
    readings: readings.map((d) => writePattern(pattern, d, null)),
    format: `a date as ${pattern}`,
    example: writePattern(pattern, { y: 2026, m: 12, d: 1 }, { h: 9, min: 30, s: 0 }),
  });
  if (hasTime(pattern)) {
    const both = byPattern(sent, pattern);
    return both === null ? fail([]) : applied(writePattern(pattern, both.date, both.time), sent);
  }
  const read = readDate(sent, pattern);
  return read.ok ? applied(writePattern(pattern, read.date, null), sent) : fail(read.readings);
}

function timeValue(sent: string, pattern: string): FormatRead {
  const time = byPattern(sent, pattern)?.time ?? readTime(sent);
  if (time === null)
    return {
      ok: false,
      readings: [],
      format: `a time as ${pattern}`,
      example: writePattern(pattern, null, { h: 14, min: 30, s: 0 }),
    };
  return applied(writePattern(pattern, null, time), sent);
}

/** A text sent to a field with this format, as stored; `room` is the field's /MaxLen. */
export function formatValue(
  sent: string,
  format: FieldFormat,
  room: number | null = null,
): FormatRead {
  switch (format.f) {
    case "number":
      return numberValue(sent, format);
    case "percent":
      return percentValue(sent, format.decimals);
    case "date":
      return dateValue(sent, format.pattern);
    case "time":
      return timeValue(sent, format.pattern);
    case "zip":
    case "zip4":
    case "phone":
    case "ssn":
      return specialValue(sent, format.f, room);
    case "mask":
      return maskValue(sent, format.mask);
    case "script":
      return { ok: true, stored: sent, rule: null };
  }
}

/** True when every value the format stores is digits, so a /MaxLen field of it may lose spaces and dashes. */
export function digitsOnly(format: FieldFormat | null): boolean {
  if (format === null) return false;
  if (format.f === "zip" || format.f === "ssn") return true;
  return format.f === "mask" && /^9+$/u.test(simplified(format.mask));
}
