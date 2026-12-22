// What a new chart on a slide shows without being asked: its values in a number format with thousands separators,
// and the currency or percent sign when its title, series names or categories say which; a bar or column chart of a
// few bars labels each bar and drops the value axis and its gridlines; and a title's "($)" goes when the labels say
// it.
import type { NewChartKind } from "@agentic-office/types";
import { renderNumber } from "../sml/index.ts";

export interface ChartLook {
  /** The format code of the values with none of their own, which their labels and caches show. */
  readonly format: string;
  /** The value axis's: the one its series share, else `format`. */
  readonly axis: string;
  /** Each bar labelled with its value, with no value axis and no gridlines. */
  readonly labelled: boolean;
  /** The title, without a unit the labels and the axis now show. */
  readonly title: string | null;
}
interface ChartIn {
  readonly kind: NewChartKind;
  readonly title: string | null;
  readonly categories: readonly string[];
  readonly series: readonly {
    readonly name: string;
    readonly values: readonly (number | null)[];
    readonly format?: string;
  }[];
  readonly numberFormat: string | null;
  /** Series drawn as another kind, or on a second axis, whose labels would stand among the bars'. */
  readonly places?: readonly { readonly series: string; readonly second: boolean }[];
  /** Its value axis and gridlines are asked for. */
  readonly axes?: true;
}

/** At most this many bars, in at most MOST_CATEGORIES groups, are labelled one by one. */
const MOST_BARS = 12;
const MOST_CATEGORIES = 8;
const CURRENCY = /[$€£¥]/u;
const PERCENT = /%|\bper ?cent\b/iu;
/** A title's last words that only name the unit: "($)", "(in $)", "(%)". */
const UNIT = /\s*\((?:in\s+)?(?:[$€£¥]|%|per ?cent)\)\s*$/iu;

/** How many decimals the values carry, at most two. */
function decimals(values: readonly number[]): number {
  let most = 0;
  for (const v of values) {
    const frac = String(Math.abs(v)).split(".")[1] ?? "";
    if (/e/iu.test(frac)) return 2;
    most = Math.max(most, frac.length);
  }
  return Math.min(most, 2);
}

/** The unit the call's words name, when they name one kind only. */
function unitOf(c: ChartIn): string | null {
  const words = [c.title ?? "", ...c.series.map((s) => s.name), ...c.categories];
  const money = words.map((w) => CURRENCY.exec(w)?.[0]).find((s) => s !== undefined) ?? null;
  const percent = words.some((w) => PERCENT.test(w));
  if (money !== null && percent) return null;
  return percent ? "%" : money;
}

/**
 * The format the values take: separators always, the sign their words name, the decimals they carry; of the series
 * with none of their own, or the one format each has.
 */
function formatOf(c: ChartIn): string {
  const [first] = c.series;
  if (first?.format !== undefined && c.series.every((s) => s.format === first.format)) return first.format;
  const values = c.series.filter((s) => s.format === undefined).flatMap((s) => s.values.filter((v): v is number => v !== null));
  const unit = unitOf(c);
  const fraction = unit === "%" && values.every((v) => Math.abs(v) <= 1);
  const d = decimals(fraction ? values.map((v) => Math.round(v * 1e6) / 1e4) : values);
  const digits = d === 0 ? "#,##0" : `#,##0.${"0".repeat(d)}`;
  if (unit === "%") return fraction ? `${digits.replace("#,##", "")}%` : `${digits}"%"`;
  if (unit === "$") return `$${digits}`;
  return unit === null ? digits : `"${unit}"${digits}`;
}

/** The one code of the series on the first value axis, `format` for those with none of their own and where they differ. */
function axisCode(c: ChartIn, format: string): string {
  const second = new Set((c.places ?? []).filter((x) => x.second).map((x) => x.series));
  const [code = format, other] = new Set(c.series.filter((s) => !second.has(s.name)).map((s) => s.format ?? format));
  return other === undefined ? code : format;
}

/** A format code the reads can draw, so the read shows the chart's values as a viewer sees them. */
export const drawable = (code: string): boolean =>
  "shown" in renderNumber({ kind: "number", n: -1234.5 }, code, false);

export function chartLook(c: ChartIn): ChartLook {
  const format = c.numberFormat ?? formatOf(c);
  const bars = c.categories.length * c.series.length;
  const labelled =
    (c.kind === "bar" || c.kind === "column") &&
    c.categories.length <= MOST_CATEGORIES &&
    bars <= MOST_BARS &&
    (c.places ?? []).length === 0 &&
    c.axes !== true;
  const shows = /[$€£¥%]/u.test(format.replaceAll(/\[[^\]]*\]/gu, ""));
  const cut = c.title?.replace(UNIT, "") ?? null;
  const title = shows && cut !== null && cut !== "" ? cut : c.title;
  return { format, axis: axisCode(c, format), labelled, title };
}
