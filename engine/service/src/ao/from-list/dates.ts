// Days a list writes in a form that is not the one every reader takes one way, 2026-05-04: 04/05/2026 is a day in May
// to one and in April to another. They stay words until a person says which comes first; then a column whose every value
// is such a day holds dates.
import { dateSerial } from "../../core/sheet-ops/index.ts";

export type DayOrder = "day" | "month";

const MONTHS = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"];
const FULL = ["january", "february", "march", "april", "may", "june", "july", "august", "september", "october", "november", "december"];
const CLOCK = "(?:[ T,]+(\\d{1,2}:\\d{2}(?::\\d{2})?)(?: ?([AaPp])\\.?[Mm]\\.?)?)?";
const NUMBERS = new RegExp(`^(\\d{1,2})([/.-])(\\d{1,2})\\2(\\d{4}|\\d{2})${CLOCK}$`, "u");
const YEAR_FIRST = new RegExp(`^(\\d{4})([/.-])(\\d{1,2})\\2(\\d{1,2})${CLOCK}$`, "u");
const DAY_NAME = new RegExp(`^(\\d{1,2})(?:st|nd|rd|th)?([ -])([A-Za-z]{3,9})\\.?,?[ -](\\d{4}|\\d{2})${CLOCK}$`, "u");
const NAME_DAY = new RegExp(`^([A-Za-z]{3,9})\\.? (\\d{1,2})(?:st|nd|rd|th)?,? (\\d{4})${CLOCK}$`, "u");

export interface Day {
  /** Its number as a workbook stores it, a time of day as a part of one. */
  readonly n: number;
  /** The number format that shows it as the list writes it, its year in four digits. */
  readonly format: string;
}

const two = (n: number): string => String(n).padStart(2, "0");
/** A year in two digits as Excel reads it: up to 29 this century's. */
const yearOf = (s: string): number => (s.length === 4 ? Number(s) : Number(s) + (Number(s) < 30 ? 2000 : 1900));
function monthOf(name: string): number {
  const n = name.toLowerCase();
  const full = FULL.indexOf(n);
  return (full >= 0 ? full : MONTHS.indexOf(n === "sept" ? "sep" : n)) + 1;
}

function clockOf(time: string | undefined, half: string | undefined): { readonly iso: string; readonly format: string } | null {
  if (time === undefined) return { iso: "", format: "" };
  const [h = 0, m = 0, s = 0] = time.split(":").map(Number);
  if (half !== undefined && (h < 1 || h > 12)) return null;
  const hour = half === undefined ? h : (h % 12) + (half.toLowerCase() === "p" ? 12 : 0);
  const seconds = time.split(":").length === 3;
  return { iso: `T${two(hour)}:${two(m)}:${two(s)}`, format: ` ${half === undefined ? "hh:mm" : "h:mm"}${seconds ? ":ss" : ""}${half === undefined ? "" : " AM/PM"}` };
}

function dayOn(year: number, month: number, day: number, time: string | undefined, half: string | undefined, format: string): Day | null {
  const clock = clockOf(time, half);
  if (clock === null) return null;
  const n = dateSerial(`${year}-${two(month)}-${two(day)}${clock.iso}`, false);
  return n === null ? null : { n, format: `${format}${clock.format}` };
}

/** The day a value writes, its numbers read in this order; null for a value that is none. */
export function dayOf(value: string, order: DayOrder): Day | null {
  const v = value.trim();
  const m = NUMBERS.exec(v);
  if (m !== null) {
    const [, a = "", mark = "/", b = "", year = ""] = m;
    const [day, month] = order === "day" ? [a, b] : [b, a];
    const padded = a.startsWith("0") || b.startsWith("0") || (a.length === 2 && b.length === 2);
    const parts = order === "day" ? ["d", "m"] : ["m", "d"];
    const format = [...parts.map((p) => (padded ? p + p : p)), "yyyy"].join(mark);
    return dayOn(yearOf(year), Number(month), Number(day), m[5], m[6], format);
  }
  const y = YEAR_FIRST.exec(v);
  if (y !== null) return dayOn(Number(y[1]), Number(y[3]), Number(y[4]), y[5], y[6], ["yyyy", "mm", "dd"].join(y[2]));
  const d = DAY_NAME.exec(v);
  if (d !== null) {
    const [long, mark] = [monthOf(d[3] ?? "") > 0 && (d[3] ?? "").length > 4, d[2] ?? " "];
    return monthOf(d[3] ?? "") === 0 ? null : dayOn(yearOf(d[4] ?? ""), monthOf(d[3] ?? ""), Number(d[1]), d[5], d[6], `d${mark}${long ? "mmmm" : "mmm"}${mark}yyyy`);
  }
  const n = NAME_DAY.exec(v);
  if (n === null || monthOf(n[1] ?? "") === 0) return null;
  return dayOn(Number(n[3]), monthOf(n[1] ?? ""), Number(n[2]), n[4], n[5], `${(n[1] ?? "").length > 4 ? "mmmm" : "mmm"} d, yyyy`);
}
