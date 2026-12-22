// The numbers of a list's column. Which mark cuts off the decimals is told by the values themselves, 12,50 or 12.50,
// and where none tells it 1,250 stays the words it is. Each value then reads as it would typed into a cell
// (xlsx/text.ts), and shows the digits the list writes.
import { typedPlain } from "../xlsx/text.ts";
import { clockTyped, fractionTyped } from "../xlsx/typed-forms.ts";
import { numberMeant } from "../xlsx/typed-number.ts";
import type { DecimalMark } from "./settings.ts";

export interface ListNumber {
  readonly n: number;
  readonly format: string | null;
}

/** A value's digits and the marks among them, with nothing but a sign, a currency or brackets around them. */
const CORE = /^[-+(\s]*[^\d\s.,]{0,4}\s?-?(\d[\d.,]*|[.,]\d+)\s?[^\d\s.,]{0,4}[)\s]*$/u;
const coreOf = (value: string): string => CORE.exec(value)?.[1] ?? "";

const WITH_COMMA = /^(?:\d{1,3}(?:\.\d{3})+,\d+|\d{1,3}(?:\.\d{3}){2,}|\d*,(?:\d{1,2}|\d{4,})|0,\d+|\d{4,},\d+)$/u;
const WITH_POINT = /^(?:\d{1,3}(?:,\d{3})+\.\d+|\d{1,3}(?:,\d{3}){2,}|\d*\.(?:\d{1,2}|\d{4,})|0\.\d+|\d{4,}\.\d+)$/u;
/** 1,250 or 1.250: a thousand and more to one reader, one and a quarter to the next. */
const TWO_WAYS = /^[1-9]\d{0,2}[.,]\d{3}$/u;
const SPACED = /^-?[1-9]\d{0,2}(?:\s\d{3})+(?:[.,]\d+)?$/u;

/** The decimal mark the values tell; "both" where some tell one and some the other, null where none tells any. */
export function markOf(values: readonly string[]): DecimalMark | "both" | null {
  let [comma, point] = [false, false];
  for (const v of values) {
    const core = coreOf(v);
    comma ||= WITH_COMMA.test(core) || (SPACED.test(v) && v.includes(","));
    point ||= WITH_POINT.test(core);
  }
  return comma && point ? "both" : comma ? "comma" : point ? "point" : null;
}

/** Whether a value is a number only once its decimal mark is known. */
export const isTwoWays = (value: string): boolean => TWO_WAYS.test(coreOf(value)) || SPACED.test(value);

const swapped = (s: string): string => s.replace(/[.,]/gu, (c) => (c === "." ? "," : "."));

/** A code such as 12E4, which typing takes for a number with a power of ten; 1.5E3 and 1E-5 are numbers. */
const POWER_CODE = /^\d+e\d+$/iu;

/**
 * What typing reads as a number and a list keeps as words: 1 1/2, which stands beside 1/2 in a column of sizes, and
 * hours past a day, 25:17, which may be a match's points.
 */
const keptWords = (v: string): boolean => fractionTyped(v) !== null || (clockTyped(v)?.n ?? 0) >= 1;

/** The number a value writes, or null for words; `mark` null leaves what reads two ways as words. */
export function numberOf(value: string, mark: DecimalMark | null): ListNumber | null {
  const v = value.trim();
  if (!/\d/u.test(v) || POWER_CODE.test(v) || keptWords(v) || (mark === null && isTwoWays(v))) return null;
  const spaced = SPACED.test(v) ? numberMeant(mark === "comma" ? v.replace(/\.(\d+)$/u, ",$1") : v) : null;
  const point = spaced ?? (mark === "comma" ? swapped(v) : v);
  const t = typedPlain(point);
  if (t.kind !== "value" || t.value === null) return null;
  if (typeof t.value === "number") return { n: t.value, format: decimalsFormat(point) };
  return typeof t.value === "object" && "number" in t.value ? { n: t.value.number, format: t.value.format } : null;
}

/** The format of a bare number whose last decimal is a 0, which General would drop. */
const decimalsFormat = (s: string): string | null => {
  const decimals = /\.(\d*0)$/u.exec(s)?.[1]?.length ?? 0;
  return decimals === 0 ? null : `0.${"0".repeat(decimals)}`;
};

const PLAIN = /^-?\d*(?:\.(\d+))?$/u;
/** What a bare number's digits show in General: those of its shortest form. */
const decimalsOf = (n: number): number => PLAIN.exec(String(n))?.[1]?.length ?? -1;

/**
 * One look for a column of numbers where that changes no digit any of them shows: two decimals where every bare number
 * has two, and thousands parted where some are and the rest have none.
 */
export function evened(column: readonly (ListNumber | null)[]): (ListNumber | null)[] {
  const isBare = (c: ListNumber | null): c is ListNumber => c !== null && (c.format === null || /^0\.0+$/u.test(c.format));
  const placesOf = (c: ListNumber): number => (c.format === null ? decimalsOf(c.n) : c.format.length - 2);
  const places = new Set(column.flatMap((c) => (isBare(c) && placesOf(c) > 0 ? [placesOf(c)] : [])));
  const only = places.size === 1 ? [...places][0] : undefined;
  const grouped = column.find((c) => c?.format?.startsWith("#,##0") === true)?.format ?? null;
  return column.map((c) => {
    if (!isBare(c)) return c;
    const own = placesOf(c);
    if (own < 0) return c;
    if (grouped !== null && own === (grouped.split(".")[1]?.length ?? 0)) return { n: c.n, format: grouped };
    return only !== undefined && own === only ? { n: c.n, format: `0.${"0".repeat(only)}` } : c;
  });
}
