// What a receipt says of a text Excel reads no time, date or number in: the form of it Excel reads, and whether the
// reader's region decides how Excel reads it. Excel reads a text by the region of the Excel that opens the file, and
// the file states none (a number format's [$-809] names the author's, not the reader's): text-reading.ts holds a US
// English region's reading, and a text a day-first, a comma-decimal or a non-dollar region reads otherwise is named.
import type { TextRegion } from "@agentic-office/contracts";
import { MONTH, readText, type ReadAs, type ReadContext } from "./text-reading.ts";

const NUMERIC_DATE = /^(\d{1,2})([/.-])(\d{1,2})(?:\2(\d{2}|\d{4}))?$/u;
const OTHER_CURRENCY = /[^\P{Sc}$€]/u;
const COMMA_NUMBER = /^[-+(]?[$€]?[\d.,]*,[\d.,]*[)%]?$/u;
const WEEKDAY = /^(?:mon|tue|wed|thu|fri|sat|sun)[a-z]*\.?,?\s+/iu;
const NO_COMMA = new RegExp(String.raw`^(${MONTH}) (\d{1,2}) (\d{4})$`, "iu");

/** A first and second number that some region reads as a month and a day. */
const asDate = (month: number, day: number): boolean =>
  month >= 1 && month <= 12 && day >= 1 && day <= 31;

/** The region whose reading of `text` differs from a US English Excel's, or null where every region reads it alike. */
export function regionOf(text: string, cx: ReadContext): TextRegion | null {
  if (cx.region != null) return null;
  const t = text.trim();
  const d = NUMERIC_DATE.exec(t);
  // 1.5 is a number here, and a date only to a region that writes 1.5.2026.
  if (d !== null && (d[2] !== "." || d[4] !== undefined)) {
    const [a, b] = [Number(d[1]), Number(d[3])];
    const differs = a !== b || d[2] === ".";
    return differs && (asDate(a, b) || asDate(b, a)) ? "day_first" : null;
  }
  if (OTHER_CURRENCY.test(t) && /\d/u.test(t)) return "currency";
  if (!COMMA_NUMBER.test(t) || readText(t, "value", cx).kind === "number") return null;
  return readText(swapped(t), "value", cx).kind === "number" ? "decimal_comma" : null;
}

/** A comma-decimal number in a US English Excel's separators: 1.234,5 as 1,234.5. */
const swapped = (t: string): string => t.replace(/[.,]/gu, (c) => (c === "," ? "." : ","));

/** Each repair of a form Excel does not read into one it does, in order. */
const REPAIRS: readonly ((t: string) => string)[] = [
  (t) => t.trim(),
  (t) => t.replace(/^(\d{1,2})\.(\d{2})(?=\s*[ap])/iu, "$1:$2"),
  (t) =>
    t.replace(
      /(\d)\s*([ap])\.?(?:(m)\.?)?$/iu,
      (_, d: string, a: string, m?: string) => `${d} ${a}${m ?? ""}`,
    ),
  (t) => t.replace(/^(\d{4}-\d{1,2}-\d{1,2})T/u, "$1 "),
  (t) => t.replace(/\b(\d{1,2})(?:st|nd|rd|th)\b/giu, "$1"),
  (t) => t.replace(WEEKDAY, ""),
  (t) => t.replace(NO_COMMA, "$1 $2, $3"),
  (t) => t.replace(/^(\d{1,2})[/.](\d{1,2})[/.](\d{2}|\d{4})$/u, "$2/$1/$3"),
  (t) => t.replace(OTHER_CURRENCY, ""),
];

/**
 * The form of `text` that Excel reads as `as`, made by the repairs above, or null where none reads. A day-first date
 * is turned month-first, and a comma-decimal number takes the US separators.
 */
export function formExcelReads(text: string, as: ReadAs, cx: ReadContext): string | null {
  if (cx.region != null) return null;
  let t = text;
  if (regionOf(text, cx) === "decimal_comma") t = swapped(t.trim());
  for (const repair of REPAIRS) {
    t = repair(t);
    if (t !== text && readText(t, as, cx).kind === "number") return t;
  }
  return null;
}
