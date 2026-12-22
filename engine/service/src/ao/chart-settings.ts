// What a chart is given beside its data, as a line says it, in the same words in a workbook's charts.md and on a slide:
// `legend: none`, `gridlines: none`, `data labels`, `value axis: 0 to 120`, `first at top`, each a part of the chart's line
// or a line of its own under it. CHART_FORMS holds them all, so what one of the two reads the other does. A colon after
// the key or none, `no legend` for `legend: none`, and the ways people write a range are read as the folder's own form.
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
  | "axes"
  | "labels"
  | "stacked"
  | "first at"
  | "alt"
  | "category axis title"
  | "value axis title"
  | "second value axis title";
export interface Setting {
  readonly key: ChartSetting;
  readonly value: string;
}

/** Each setting as a line writes it. */
export const CHART_FORMS: Readonly<Record<ChartSetting, string>> = {
  title: 'title "Tins by month"',
  axes: 'axes "Month" / "Tins"',
  "category axis title": 'category axis title "Month"',
  "value axis title": 'value axis title "Tins"',
  "second value axis title": 'second value axis title "Share"',
  "value axis": "value axis 0 to 120",
  "second value axis": "second value axis 0 to 1",
  "number format": "values as #,##0.0",
  "data labels": "data labels",
  gridlines: "gridlines none",
  legend: "legend top",
  labels: "labels low",
  stacked: "stacked",
  "first at": "first at bottom",
  alt: 'alt "Tins rose in May"',
};

const OFF = /^(?:none|no|off|hidden|hide|false|removed?)$/iu;
const ON = /^(?:|on|yes|true|shown?|values?|all)$/iu;
const NOT = /^(?:no|without|hide|remove) (?:the |any )?(legend|grid ?lines|data labels|value labels|title|chart title)$/iu;
const SWITCH = /^(legend|grid ?lines|data labels|value labels)(?:: ?| |$)(.*)$/iu;
const SECOND = "second(?:ary)?(?: value)? axis|right(?:-hand)? axis";
const ENDS = new RegExp(`^(value axis|axis|y[- ]axis|${SECOND})(?::| range:?| scale:?)? (?!title\\b)(.+)$`, "iu");
const AXIS_TITLE = new RegExp(`^(category axis|value axis|${SECOND}) title(?:: ?| |$)(.*)$`, "iu");
const FORMAT = /^(?:number format:?|values as:?) (.+)$/iu;
const TITLE = /^(?:chart )?title(?:: ?| (?="))(.*)$/iu;
const AXES = /^axes:? (.+)$/iu;
const STACKED = /^(?:(100 ?%|percent|full) )?stacked(?: (?:to )?(100 ?%))?(?:: ?(?:yes|on|true))?$/iu;
const FIRST_AT = /^first(?: category| bar| item)?:? (?:at )?(?:the )?(top|bottom)$/iu;
const LABELS = /^labels:? (.+)$/iu;
const ALT = /^alt(?: text)?:? (.+)$/iu;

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
  const plain = [["axes", AXES], ["labels", LABELS], ["first at", FIRST_AT], ["alt", ALT]] as const;
  for (const [key, form] of plain) {
    const value = form.exec(s)?.[1]?.trim();
    if (value !== undefined) return { key, value: key === "alt" || key === "axes" ? value : value.toLowerCase() };
  }
  const stacked = STACKED.exec(s);
  if (stacked !== null) return { key: "stacked", value: (stacked[1] ?? stacked[2]) === undefined ? "stacked" : "100% stacked" };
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
  if (kind === "pie" && /axis|axes|gridlines|^labels/u.test(key)) return `a pie has no axes: take \`${key}\` off`;
  if (key === "first at" && kind !== null && kind !== "bar")
    return `a ${kind} chart's first category stands at the left: \`first at\` says which end of a bar chart its first bar is at, so take it off`;
  return key.startsWith("second") && !second
    ? `no series stands on a second axis: write \`on second axis\` on the line of the one that should, or \`${key.replace("second ", "")}\``
    : null;
}

/** The words of `s` parted at each `by` outside quotes; `marks` are what quotes them. */
export function parted(s: string, by: string, marks = '"'): string[] {
  let mark = "";
  for (let k = 0; k < s.length; k++) {
    const c = s[k] ?? "";
    if (mark !== "") mark = c === mark ? "" : mark;
    else if (s.startsWith(by, k)) return [s.slice(0, k), ...parted(s.slice(k + by.length), by, marks)];
    else if (marks.includes(c)) mark = c;
  }
  return [s];
}

/** Words in quotes without them; null for `none` and `untitled`. */
export const unquoted = (s: string): string | null => {
  const t = s.trim();
  if (t === "none" || t === "untitled") return null;
  return t.startsWith('"') && t.endsWith('"') && t.length >= 2 ? t.slice(1, -1) : t;
};

/** Whether each series' points are labelled: as the chart's line says, but where a series' own words say otherwise. */
export const labelsAsked = (whole: boolean, series: readonly { readonly asks: SeriesAsks }[]): boolean[] =>
  series.map((s) => s.asks.labels ?? whole);
