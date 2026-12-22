// What a chart is given beside its data, as a line says it, in the same words in a workbook's charts.md and on a slide:
// `legend: none`, `gridlines: none`, `data labels`, `value axis: 0 to 120`, `value axis title: "Tins"`. A colon after the
// key or none, `no legend` for `legend: none`, and the ways people write a range are read as the folder's own form.
import type { ChartKind } from "@agentic-office/types";
import type { SeriesAsks } from "./chart-series-asks.ts";
import { chartNumber } from "./deck/chart-number.ts";

export type ChartSetting =
  | "legend"
  | "gridlines"
  | "data labels"
  | "value axis"
  | "second value axis"
  | "number format"
  | "title"
  | "category axis title"
  | "value axis title"
  | "second value axis title";
export interface Setting {
  readonly key: ChartSetting;
  readonly value: string;
}

const OFF = /^(?:none|no|off|hidden|hide|false|removed?)$/iu;
const ON = /^(?:|on|yes|true|shown?|values?|all)$/iu;
const NOT = /^(?:no|without|hide|remove) (?:the |any )?(legend|grid ?lines|data labels|value labels|title|chart title)$/iu;
const SWITCH = /^(legend|grid ?lines|data labels|value labels)(?:: ?| |$)(.*)$/iu;
const SECOND = "second(?:ary)?(?: value)? axis|right(?:-hand)? axis";
const ENDS = new RegExp(`^(value axis|axis|y[- ]axis|${SECOND})(?::| range:?| scale:?)? (?!title\\b)(.+)$`, "iu");
const AXIS_TITLE = new RegExp(`^(category axis|value axis|${SECOND}) title(?:: ?| |$)(.*)$`, "iu");
const FORMAT = /^(?:number format:?|values as:?) (.+)$/iu;
const TITLE = /^(?:chart )?title: ?(.*)$/iu;

/** Words for a legend's side, by the folder's own. */
const SIDES: Readonly<Record<string, string>> = { below: "bottom", under: "bottom", above: "top", "top-right": "top right" };
const GRIDS: Readonly<Record<string, string>> = { value: "values", "value axis": "values", category: "categories", "category axis": "categories", all: "both" };

function switched(name: string, given: string): Setting {
  const value = given.trim();
  const low = value.toLowerCase();
  if (/^legend/iu.test(name)) {
    const at = low.replace(/^(?:at|on|to|in) /u, "").replace(/^the /u, "");
    return { key: "legend", value: OFF.test(at) ? "none" : (SIDES[at] ?? at) };
  }
  if (/^grid/iu.test(name)) return { key: "gridlines", value: OFF.test(low) ? "none" : ON.test(low) && low !== "all" ? "values" : (GRIDS[low] ?? low) };
  return { key: "data labels", value: OFF.test(low) ? "none" : ON.test(low) ? "on" : value };
}

/** A range as people write one, `min 0 max 100`, `0 - 100` or `from 0`, as `0 to 100`; other words as they are. */
function rangeOf(given: string): string {
  const v = given.trim().replace(/^from /iu, "");
  const ends = /^(?:min(?:imum)?:? (\S+?))?(?:,|;| and)? ?(?:max(?:imum)?:? (\S+))?$/iu.exec(v);
  if (ends !== null && (ends[1] ?? ends[2]) !== undefined) return `${ends[1] ?? "auto"} to ${ends[2] ?? "auto"}`;
  const dash = /^(\S+?) ?(?:–|—|\.\.+| - ) ?(\S+)$/u.exec(v);
  if (dash !== null) return `${dash[1] ?? ""} to ${dash[2] ?? ""}`;
  return /^from /iu.test(given.trim()) && !v.includes(" ") ? `${v} to auto` : v;
}

/** The setting a line or a part of one names, its key and value in the folder's form; null for one that names none. */
export function settingOf(words: string): Setting | null {
  const s = words.trim();
  const not = NOT.exec(s)?.[1];
  if (not !== undefined) return /title/iu.test(not) ? { key: "title", value: "none" } : switched(not, "none");
  const on = SWITCH.exec(s);
  if (on !== null) return switched(on[1] ?? "", on[2] ?? "");
  const title = AXIS_TITLE.exec(s);
  if (title !== null) return { key: `${axisOf(title[1] ?? "")} title`, value: (title[2] ?? "").trim() };
  const ends = ENDS.exec(s);
  // Bare `axis` and `y axis` are read where a range follows, not `y axis: hidden`.
  const ranged = ends !== null && (/^(?:value|second)/iu.test(ends[1] ?? "") || /\d/u.test(ends[2] ?? ""));
  if (ends !== null && ranged) return { key: axisOf(ends[1] ?? "") === "second value axis" ? "second value axis" : "value axis", value: rangeOf(ends[2] ?? "") };
  const format = FORMAT.exec(s)?.[1];
  if (format !== undefined) return { key: "number format", value: format.trim() };
  const own = TITLE.exec(s);
  return own === null ? null : { key: "title", value: (own[1] ?? "").trim() };
}

const axisOf = (name: string): "category axis" | "value axis" | "second value axis" => {
  const low = name.toLowerCase();
  if (low === "category axis") return low;
  return /^(?:value axis|axis|y[- ]axis)$/u.test(low) ? "value axis" : "second value axis";
};

/** A value axis's two ends as a line writes them: each a number, or auto where the application sets it. */
export const endsText = (min: number | null, max: number | null): string => `${min ?? "auto"} to ${max ?? "auto"}`;

/** Those ends, null for auto; a string says why the line is none. */
export function endsOf(text: string): { readonly min: number | null; readonly max: number | null } | string {
  const ends = /^(\S+) to (\S+)$/u.exec(text.trim());
  const end = (s: string): number | null | undefined => {
    if (s === "auto") return null;
    const v = chartNumber(s);
    return v == null ? undefined : v.percent ? v.n / 100 : v.n;
  };
  const [min, max] = [end(ends?.[1] ?? ""), end(ends?.[2] ?? "")];
  if (min === undefined || max === undefined)
    return "a value axis is its start and end, each a number or auto, as `0 to auto`";
  if (min !== null && max !== null && min >= max)
    return `a value axis starts below its end: ${min} is not below ${max}`;
  return { min, max };
}

/** The gridlines a line may ask for, the first those of a chart that says nothing of them. */
export const GRIDLINES = ["values", "categories", "both", "none"] as const;
export const isGridlines = (s: string): s is (typeof GRIDLINES)[number] => GRIDLINES.some((g) => g === s);

/** Why a chart of `kind`, with or without a second value axis, has none of what a setting names; null where it does. */
export function settingWhy(kind: ChartKind | null, second: boolean, key: ChartSetting): string | null {
  if (kind === "pie" && /axis|gridlines/u.test(key)) return `a pie has no axes: take \`${key}\` off`;
  return key.startsWith("second") && !second
    ? `no series stands on a second axis: write \`on second axis\` on the line of the one that should, or \`${key.replace("second ", "")}\``
    : null;
}

/** Whether each series' points are labelled: as the chart's line says, but where a series' own words say otherwise. */
export const labelsAsked = (whole: boolean, series: readonly { readonly asks: SeriesAsks }[]): boolean[] =>
  series.map((s) => s.asks.labels ?? whole);
