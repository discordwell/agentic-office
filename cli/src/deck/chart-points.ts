// A series' values as its line gives them, for a save to send. The folder shows a value as the chart's number format
// draws it, `6%` for 0.0634 or `40k` for 40200, so a point whose category and words stand as the folder showed them is
// sent as kept, and the file's own number stays; a value typed in the format's form, `57k`, is the number it draws.
import {
  chartNumber,
  formatsOf,
  noNumberWhy,
  type ChartNode,
  type SeriesNode,
} from "@agentic-office/service/ao/deck";
import { formatKind } from "@agentic-office/service/core/sml";
import { q } from "./change.ts";

/** `n` with its point moved `by` places, from its digits: 4.35 by 6 is 4350000, which 4.35 * 1e6 is not. */
const shifted = (n: number, by: number): number => {
  const [digits = "", power = "0"] = String(n).split("e");
  return Number(`${digits}e${Number(power) + by}`);
};

/** A value as written, `%` a hundredth when the read showed `%`; null for a point with no value, undefined for no number. */
export function valueOf(s: string, percent: boolean): number | null | undefined {
  const v = chartNumber(s);
  if (v == null) return v;
  return v.percent && percent ? shifted(v.n, -2) : v.n;
}

/** Whether a number format scales by 100, as `0%` does and `0"%"` does not. */
export const isPercent = (code: string): boolean => formatKind(code) === "percent";

/**
 * Whether a `%` written on a series' values is a hundredth: the chart's own number format says so, or, with no
 * `number format:` line, its values drawn with a `%`.
 */
export function hundredths(c: ChartNode, s: SeriesNode): boolean {
  const own = c.numberFormat === null ? null : formatsOf(c.numberFormat.text).own;
  // A chart whose format draws no sign may hold a series drawn in its own, as a rate beside sums is.
  return own === null || !own.includes("%") ? s.values.some((v) => v.trim().endsWith("%")) : isPercent(own);
}

/** The code of a series typed all in per cent, `0%` or as many decimals as it has; null for any other. */
export function percentCode(s: SeriesNode): string | null {
  const read = s.values.flatMap((v) => chartNumber(v) ?? []);
  if (read.length === 0 || !read.every((v) => v.percent)) return null;
  const most = Math.max(...s.values.map((v) => /[.](\d+)\s*%/u.exec(v)?.[1]?.length ?? 0));
  return most === 0 ? "0%" : `0.${"0".repeat(Math.min(most, 3))}%`;
}

const LITERAL = /"([^"]*)"/gu;
/** The commas after a code's last digit, each a thousand its drawn number is divided by. */
const SCALED = /[0#?](,+)(?![0#?,.])/u;

/** A value typed with the words the format draws beside its digits, `57k` in `#,##0,"k"`: 57000; undefined for another. */
function drawnIn(code: string, s: string): number | undefined {
  const section = code.split(";")[0] ?? "";
  const words = [...section.matchAll(LITERAL)].map((m) => (m[1] ?? "").trim()).filter((w) => w !== "");
  if (words.length === 0 || !words.every((w) => s.includes(w))) return undefined;
  const v = chartNumber(words.reduce((t, w) => t.replace(w, ""), s));
  if (v == null || v.percent) return undefined;
  return shifted(v.n, 3 * (SCALED.exec(section.replace(LITERAL, ""))?.[1]?.length ?? 0));
}

/** A value as written or as `code` draws it; null for a point with no value, undefined for no number. */
export function valueIn(code: string | null, s: string, percent: boolean): number | null | undefined {
  const v = valueOf(s, percent);
  return v === undefined && code !== null ? drawnIn(code, s) : v;
}

/** How a series' values are read. */
export interface ReadIn {
  readonly percent: boolean;
  /** The number format they are drawn in; null where the chart names none. */
  readonly code: string | null;
  /** For each value, the point the chart holds it at, or null (keptIn). */
  readonly kept: readonly (number | null)[];
}

/** A series' values as numbers, or why its line gives none, with what to write. */
export function numbersOf(
  s: SeriesNode,
  { percent, code, kept }: ReadIn,
): { readonly values: (number | null)[] } | { readonly why: string } {
  if (s.unread !== undefined) return { why: s.unread };
  // Where a % is a hundredth, 55 beside 40% would be drawn a hundred times as high as typed.
  const signed = s.values.find((v) => chartNumber(v)?.percent === true);
  const bare = s.values.find((v) => chartNumber(v)?.percent === false && valueOf(v, false) !== 0);
  if (percent && signed !== undefined && bare !== undefined)
    return { why: `${q(bare)} has no % and ${q(signed)} has one: write every value of a series with its %, or none` };
  const values: (number | null)[] = [];
  for (const [k, v] of s.values.entries()) {
    const n = valueIn(code, v, percent);
    // A kept point's number is the file's, whatever its words are.
    if (n === undefined && (kept[k] ?? null) === null) return { why: `${q(v)} ${noNumberWhy(v)}` };
    values.push(n ?? null);
  }
  return { values };
}

/**
 * For each category as it is now, the one from 0 it was: the one of its name, each taken once, else the one at its
 * place where their number stands and that one's name is gone; null for a new one.
 */
function categoriesWere(base: ChartNode, now: ChartNode): (number | null)[] {
  const [was, is] = [base.categories?.list ?? [], now.categories?.list ?? []];
  const free = new Set(was.keys());
  const named = is.map((name) => {
    const k = [...free].find((x) => was[x] === name);
    if (k !== undefined) free.delete(k);
    return k ?? null;
  });
  return named.map((k, i) => k ?? (was.length === is.length && free.has(i) ? i : null));
}

/** For each value of a series' line, the point of `was` whose number it keeps: its category's, its words the same. */
export function keptIn(base: ChartNode, now: ChartNode, was: SeriesNode | undefined, is: SeriesNode): (number | null)[] {
  const from = categoriesWere(base, now);
  return is.values.map((v, i) => {
    const k = base.categories === null ? i : (from[i] ?? null);
    return k !== null && was?.values[k] === v ? k : null;
  });
}
