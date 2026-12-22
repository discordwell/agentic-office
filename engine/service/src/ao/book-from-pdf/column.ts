// A column's printed words as a workbook's values: a figure as its number and a date as its day, each with the number
// format that shows it as printed, and words as words. What one cell cannot say, whether "1,234" is over a thousand or
// just over one, or which figure of 03/04/2026 is the day, the other cells of its column say, then the table's, then
// the file's; where none does, the cell keeps its words and says why. A value whose format would not show the printed
// words again is not written.
import { renderNumber } from "../../core/sml/numfmt.ts";
import { dayOf, serialOf, type Day } from "./day.ts";
import { eitherWay, figureOf, partedOf, plainSpaces, type Figure, type Parted, type Sign } from "./figure.ts";

export type Value =
  | { readonly k: "words"; readonly text: string }
  | { readonly k: "number" | "date"; readonly n: number; readonly format: string };

export interface CellValue {
  readonly value: Value;
  /** Why a figure or a date was left as words; null for a cell read whole. */
  readonly doubt: string | null;
}

/** What the figures and dates of some cells show of how they are written; each null where none shows it, or two differ. */
export interface Habits {
  readonly point: "." | "," | null;
  readonly dayFirst: boolean | null;
}

export interface ColumnCell {
  /** Its words with no footnote mark. */
  readonly text: string;
  /** Its words stand at the column's right. */
  readonly right: boolean;
}

const only = <T>(values: readonly T[]): T | null => (new Set(values).size === 1 ? (values[0] ?? null) : null);

/** What cells show by themselves: a fraction's mark no other reading takes, a day over 12. */
export function habitsOf(texts: readonly string[]): Habits {
  const points = texts.flatMap((t) => {
    const f = figureOf(t);
    const point = f === null || eitherWay(f.body) ? null : (partedOf(f.body, null)?.point ?? null);
    return point === null ? [] : [point];
  });
  const orders = texts.flatMap((t) => {
    const d = dayOf(t);
    if (d === null || d.day !== null || (d.pair[0] > 12) === (d.pair[1] > 12)) return [];
    return [d.pair[0] > 12];
  });
  return { point: only(points), dayFirst: only(orders) };
}

/** The first of some habits that says each. */
export const habitsFrom = (all: readonly Habits[]): Habits => ({
  point: all.find((h) => h.point !== null)?.point ?? null,
  dayFirst: all.find((h) => h.dayFirst !== null)?.dayFirst ?? null,
});

const quoted = (s: string): string => (s === "" || s === "%" || s === " %" ? s : `"${s.replaceAll('"', "")}"`);

/** A figure's format: its digits as printed, its currency and unit round them, and how it says a number under zero. */
function formatOf(f: Figure, p: Parted, grouped: boolean, sign: Sign): string {
  const digits = `${grouped ? "#,##0" : p.whole === "" ? "" : "0"}${p.fraction === "" ? "" : `.${"0".repeat(p.fraction.length)}`}`;
  const [before, after] = [quoted(f.before), quoted(f.after)];
  const shown = `${before}${digits}${after}`;
  if (sign === "brackets") return `${shown};(${shown})`;
  if (sign === "inner") return `${shown};${before}-${digits}${after}`;
  if (sign === "after") return `${shown};${shown}-`;
  return sign === "plus" ? `+${shown};-${shown};${shown}` : shown;
}

function numberOf(f: Figure, p: Parted): number {
  const below = f.sign !== "none" && f.sign !== "plus";
  const power = f.after.trim() === "%" ? "e-2" : "";
  return Number(`${below ? "-" : ""}${p.whole === "" ? "0" : p.whole}.${p.fraction === "" ? "0" : p.fraction}${power}`);
}

/** Printed words as a number format draws them: one space, a plain minus, a comma in thousands and a point before a fraction. */
function asDrawn(words: string, p: Parted): string {
  const text = plainSpaces(words).replace(/[\u2212\u2013]/gu, "-");
  const body = /\d(?:[\d.,'\u2019 ]*\d)?|[.,]\d+/u.exec(text)?.[0] ?? "";
  const whole = p.grouped ? p.whole.replace(/\B(?=(?:\d{3})+$)/gu, ",") : p.whole;
  return text.replace(body, `${whole}${p.fraction === "" ? "" : `.${p.fraction}`}`);
}

const shownAs = (n: number, format: string): string | null => {
  const r = renderNumber({ kind: "number", n }, format, false);
  return "shown" in r ? r.shown : null;
};

const words = (text: string, doubt: string | null = null): CellValue => ({ value: { k: "words", text }, doubt });

/** Excel keeps 15 digits of a number: a longer one is a code. */
const MOST_DIGITS = 15;

interface Figures {
  readonly point: "." | "," | null;
  readonly grouped: boolean;
  readonly sign: Sign;
}

function numberCell(cell: ColumnCell, f: Figure, c: Figures): CellValue {
  if (eitherWay(f.body) && c.point === null)
    return words(cell.text, `"${cell.text}" may be over a thousand or a fraction: no other figure of the file shows which mark its fractions take`);
  const p = partedOf(f.body, c.point);
  if (p === null || p.whole.length + p.fraction.length > MOST_DIGITS) return words(cell.text);
  if (/\d \d/u.test(f.body) && !cell.right && p.fraction === "")
    return words(cell.text, `"${cell.text}" may be one number or a code in parts`);
  const n = numberOf(f, p);
  const sign = f.sign === "none" || f.sign === "minus" ? c.sign : f.sign;
  const wide = p.grouped || (c.grouped && p.whole.length <= 3);
  const drawn = asDrawn(cell.text, p);
  const format = [formatOf(f, p, wide, f.sign === "minus" ? "none" : sign), formatOf(f, p, wide, f.sign)].find((x) => shownAs(n, x) === drawn);
  return format === undefined ? words(cell.text, `"${cell.text}" is no figure a cell can show as printed`) : { value: { k: "number", n, format }, doubt: null };
}

/** The marks round a column's figures that a unit makes: whether every figure has one unit. */
const oneUnit = (all: readonly Figure[]): boolean => new Set(all.map((f) => f.after.trim())).size === 1;

/**
 * Whether a column's figures number things: one starts with a zero, as "00412"; or, none at the column's right, two
 * print one number in two ways or fractions of two lengths end in a zero, as clauses and versions 1.9, 1.10 and 2.0 do.
 */
function numbersThings(all: readonly { readonly f: Figure; readonly right: boolean }[]): boolean {
  const plain = all.filter(({ f }) => f.before === "" && f.after === "" && f.sign === "none");
  if (plain.length < all.length) return false;
  if (all.some(({ f }) => /^0\d+$/u.test(f.body))) return true;
  if (all.some((a) => a.right)) return false;
  const fractions = all.flatMap(({ f }) => /^\d+[.,](\d+)$/u.exec(f.body)?.[1] ?? []);
  if (fractions.length === all.length && new Set(fractions.map((x) => x.length)).size > 1 && fractions.some((x) => x.endsWith("0"))) return true;
  const seen = new Map<number, string>();
  return all.some(({ f }) => {
    const n = Number(f.body.replace(",", "."));
    const had = seen.get(n);
    seen.set(n, f.body);
    return !Number.isNaN(n) && had !== undefined && had !== f.body;
  });
}

interface Days {
  readonly dayFirst: boolean | null;
  readonly zero: boolean;
  readonly whole: boolean;
}

function dateCell(cell: ColumnCell, d: Day, c: Days): CellValue {
  const [one, two] = d.pair;
  const dayFirst = d.day !== null ? true : one > 12 ? true : two > 12 ? false : c.dayFirst;
  if (dayFirst === null && one !== two)
    return words(cell.text, `"${cell.text}" is day ${one} of month ${two} or day ${two} of month ${one}: no other date of the file shows which comes first`);
  const [day, month] = d.day !== null && d.month !== null ? [d.day, d.month] : dayFirst === false ? [two, one] : [one, two];
  const n = serialOf(d.year, month, day);
  if (n === null) return words(cell.text, `"${cell.text}" is a day no calendar has`);
  if (d.weekday !== null && new Date(Date.UTC(d.year, month - 1, day)).getUTCDay() !== d.weekday)
    return words(cell.text, `"${cell.text}" names another day of the week than its date's`);
  const [dd, mm] = c.zero ? ["dd", "mm"] : ["d", "m"];
  const [first, second] = dayFirst === false ? [mm, dd] : [dd, mm];
  const name = (d.whole ?? c.whole) ? "mmmm" : "mmm";
  const format = d.form
    .replace("MMM", name)
    .replace(/D/u, dd)
    .replace(/M/u, mm)
    .replace(/1/u, first)
    .replace(/2/u, second);
  return { value: { k: "date", n, format: format.replace(/,/gu, "\\,") }, doubt: null };
}

/**
 * A column's cells as values, read together; `beyond`: what its table's and its file's other cells show; `commas`: the
 * file's language writes a comma before a fraction, so "1,234" is no thousand by itself.
 */
export function readColumn(cells: readonly ColumnCell[], beyond: Habits, commas: boolean): CellValue[] {
  const read = cells.map((c) => ({ c, d: dayOf(c.text), f: figureOf(c.text) }));
  const figures = read.flatMap(({ c, d, f }) => (d === null && f !== null ? [{ f, right: c.right }] : []));
  const days = read.flatMap(({ d }) => (d === null ? [] : [d]));
  const habits = habitsFrom([habitsOf(cells.map((c) => c.text)), beyond]);
  // Whole numbers with commas and no sign of a comma's other use are thousands, as English writes them.
  const thousands = !commas && figures.every(({ f }) => !eitherWay(f.body) || f.body.includes(","));
  const point = habits.point ?? (thousands ? "." : null);
  const parted = figures.map(({ f }) => partedOf(f.body, point));
  const c: Figures = {
    point,
    grouped: parted.some((p) => p?.grouped === true),
    sign: figures.some(({ f }) => f.sign === "brackets") ? "brackets" : "none",
  };
  const d: Days = { dayFirst: habits.dayFirst, zero: days.some((x) => x.zero), whole: days.some((x) => x.whole === true) };
  const units = oneUnit(figures.map(({ f }) => f));
  const things = numbersThings(figures);
  return read.map(({ c: cell, d: day, f }) => {
    if (day !== null) return dateCell(cell, day, d);
    if (f === null || things || (f.unit && !units)) return words(cell.text);
    return numberCell(cell, f, c);
  });
}
