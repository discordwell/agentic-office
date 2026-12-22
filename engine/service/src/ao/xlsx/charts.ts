// A workbook's charts.md: per sheet, a chart a line in its parts, `chart 1: column "Q3 by depot" · at J3:Q17 ·
// categories A4:A9 · series C4:C9 named C3 · axes "Depot" / "Deliveries"`. A changed line is an edit of that chart, a
// removed one deletes it, and a `chart:` line with no number adds one. A chart the writer cannot change is a line of
// its own kind, kept as it is. A legend, the category labels' place, each point's value and the alternative text are
// parts in Excel's words: sheet.chart's wire has none of them for a chart it changes, so a save lays them on the parsed
// op (diff-charts.ts, edits.ts). A line is read back by chart-parse.ts.
import {
  fact,
  guideText,
  type GuideForm,
  type GuideLine,
} from "@agentic-office/contracts/folder";
import {
  formatA1,
  type ChartFirstAt,
  type ChartGridlines,
  type ChartKind,
  type ChartLegendAt,
  type ChartStack,
  type ChartTickLabels,
} from "@agentic-office/types";
import { LEGEND_WORDS } from "../../core/charts/index.ts";
import type { ChartModel, WorkbookModel } from "../../core/sml/index.ts";
import { asksOf, asksWords, type SeriesAsks } from "../chart-series-asks.ts";
import { endsText, GRIDLINES } from "../chart-settings.ts";
import { chartTables, type ChartTable } from "./chart-tables.ts";

export interface ChartSeries {
  readonly values: string;
  readonly name: string | null;
  /** What it is drawn as where that is not the chart's kind, and whether on the second value axis. */
  readonly asks: SeriesAsks;
}
export interface ChartParts {
  readonly kind: ChartKind;
  readonly title: string | null;
  readonly at: string | null;
  readonly categories: string | null;
  readonly series: readonly ChartSeries[];
  readonly axes: { readonly categories: string | null; readonly values: string | null } | null;
  /** The second value axis's title; null for none. */
  readonly second: string | null;
  /** The code the value axis and the data labels draw in; null for General. */
  readonly numberFormat: string | null;
  /** Where the legend sits; null: none, or a new chart's default. */
  readonly legend: ChartLegendAt | "none" | null;
  /** Where the category axis's labels sit; null: not written, next to the axis or a new chart's default. */
  readonly labels: ChartTickLabels | null;
  /** How its series stack; null: side by side. */
  readonly stack: ChartStack | null;
  /** A bar chart's end for its first category; null: another chart, or a new bar chart's default, the top. */
  readonly firstAt: ChartFirstAt | null;
  /** Each point's value written at it; false for a chart where only some series write theirs. */
  readonly labelled: boolean;
  /** The axes its gridlines run from; null: its values', no axes, or a new chart's default. */
  readonly gridlines: ChartGridlines | null;
  /** Where its value axis starts and ends, `0 to auto`, and its second one; null where the application sets both. */
  readonly ends: string | null;
  readonly secondEnds: string | null;
  /** Its alternative text; null for none. */
  readonly alt: string | null;
}
export interface ChartLine {
  readonly sheet: string;
  readonly n: number;
  readonly key: string;
  readonly line: number;
  readonly text: string;
  /** null: a chart the writer keeps as it is. */
  readonly parts: ChartParts | null;
}
export interface ChartsLayout {
  readonly text: string;
  /** The lists of a sheet a chart may draw, for a line that names no cells of its own. */
  readonly tables: (sheet: string) => readonly ChartTable[];
  readonly lines: ReadonlyMap<string, ChartLine>;
}

export const CHARTS_HEAD: readonly GuideLine[] = [
  fact(
    "# The charts of each sheet, a chart a line, under its sheet's ## heading. Change a line's parts to change its chart,",
  ),
  fact(
    '# remove the line to delete it, or add `chart: column "Title" · at H2:N18 · categories A2:A9 · series B2:B9 named B1`',
  ),
  fact(
    "# (kinds: column, bar, line, pie, area, and scatter, whose categories are its x values) to add one. Other parts:",
  ),
  fact(
    "# `, as line` after a series draws it as a line among a column chart's columns, `, on second axis` on an axis of its own at the right (a rate beside amounts),",
  ),
  fact(
    "# `, colour C0504D` or `, colour accent2` after a series draws it in that colour, `, data labels` writes its values alone,",
  ),
  fact(
    '# `axes "Month" / "Sales"` (`none` for an axis with no title; a third for the second axis), `values as $#,##0` (the code its value axis and data labels draw in),',
  ),
  fact(
    "# `data labels` (each point's value written at it), `alt \"Sales fell in May\"` (what it says, for a reader who cannot see it),",
  ),
  fact(
    "# `value axis 0 to 100` (its least and greatest value, `auto` for Excel's own; `second value axis 0 to 1`), `gridlines none` (values, categories, both),",
  ),
  fact(
    "# `legend bottom` (top, left, right, top right, none), `labels low` (the category axis's labels: low, high, none, next to axis),",
  ),
  fact(
    "# `stacked` or `100% stacked` (a column, bar or area chart's series one on another, so each stack is their total), `first at top` or `first at bottom` (the end a bar chart draws its first category's bar at; a new one, the top).",
  ),
];

/** The kinds a chart line names, in the order its guide lists them. */
export const KINDS: readonly ChartKind[] = ["column", "bar", "line", "pie", "area", "scatter"];
/** Excel's words for an axis's label position, by the values the file holds. */
export const LABEL_WORDS: Readonly<Record<ChartTickLabels, string>> = {
  nextTo: "next to axis",
  low: "low",
  high: "high",
  none: "none",
};
export const STACK_WORDS: Readonly<Record<ChartStack, string>> = {
  stacked: "stacked",
  percent: "100% stacked",
};
export const LABELLED = "data labels";
export const keyOf = <K extends string>(words: Readonly<Record<K, string>>, word: string): K | undefined =>
  (Object.keys(words) as K[]).find((k) => words[k] === word);

/** A reference as stored, its "$" dropped: "Summary!C4:C10". */
const plain = (ref: string | null): string | null =>
  ref === null ? null : ref.replaceAll("$", "");
/** A text as a line writes it between its quotes: on one line, its own quotes single. */
export const lineWords = (s: string | null): string | null =>
  s === null ? null : s.replaceAll('"', "'").replace(/\s+/gu, " ").trim();
const quoted = (s: string | null): string => (s === null ? "none" : `"${lineWords(s) ?? ""}"`);

export function chartText(n: number | null, p: ChartParts): string {
  const head = `chart${n === null ? "" : ` ${n}`}: ${p.kind} ${p.title === null ? "untitled" : quoted(p.title)}`;
  const titles = [p.axes?.categories ?? null, p.axes?.values ?? null, ...(p.second === null ? [] : [p.second])];
  const legend = p.legend === "none" ? "none" : p.legend === null ? null : LEGEND_WORDS[p.legend];
  return [
    head,
    ...(p.at === null ? [] : [`at ${p.at}`]),
    ...(p.categories === null ? [] : [`categories ${p.categories}`]),
    ...p.series.map((s) => [`series ${s.values}${s.name === null ? "" : ` named ${s.name}`}`, ...asksWords(p.kind, s.asks)].join(", ")),
    ...(p.axes === null && p.second === null ? [] : [`axes ${titles.map(quoted).join(" / ")}`]),
    ...(p.labelled ? [LABELLED] : []),
    ...(p.numberFormat === null ? [] : [`values as ${p.numberFormat}`]),
    ...(p.ends === null ? [] : [`value axis ${p.ends}`]),
    ...(p.secondEnds === null ? [] : [`second value axis ${p.secondEnds}`]),
    ...(p.gridlines === null ? [] : [`gridlines ${p.gridlines}`]),
    ...(legend === null ? [] : [`legend ${legend}`]),
    ...(p.labels === null ? [] : [`labels ${LABEL_WORDS[p.labels]}`]),
    ...(p.stack === null ? [] : [STACK_WORDS[p.stack]]),
    ...(p.firstAt === null ? [] : [`first at ${p.firstAt}`]),
    ...(p.alt === null ? [] : [`alt ${quoted(p.alt)}`]),
  ].join(" · ");
}

const legendOf = (v: string | null): ChartLegendAt | null =>
  v !== null && v in LEGEND_WORDS ? (v as ChartLegendAt) : null;
/** Labels next to the axis are Excel's default, which a line need not show. */
const labelsOf = (v: string | null): ChartTickLabels | null =>
  v !== null && v !== "nextTo" && v in LABEL_WORDS ? (v as ChartTickLabels) : null;

const endsIn = (e: ChartModel["ends"]): string | null => (e === null || (e.min === null && e.max === null) ? null : endsText(e.min, e.max));

/** What the line of a chart's series says of it beside its cells. */
function asksIn(c: ChartModel, kind: ChartKind, i: number): SeriesAsks {
  const s = c.looks[i];
  return {
    ...asksOf(kind, c.places?.[i]),
    ...(s?.labels === true && !c.labelled ? { labels: true } : {}),
    ...(s?.colour == null ? {} : { colour: s.colour }),
  };
}

function partsOf(c: ChartModel): ChartParts | null {
  const { kind } = c;
  if (kind === null) return null;
  return {
    kind,
    title: c.title,
    at: c.at === null ? null : formatA1(c.at, null),
    categories: plain(c.series[0]?.categories ?? null),
    series: c.series.flatMap((s, i) =>
      s.values === null ? [] : [{ values: plain(s.values) ?? "", name: plain(s.name), asks: asksIn(c, kind, i) }],
    ),
    axes: c.axes,
    second: c.secondTitle,
    numberFormat: c.numberFormat,
    legend: legendOf(c.legend),
    labels: labelsOf(c.tickLabels),
    stack: c.stack,
    firstAt: c.firstAt,
    labelled: c.labelled,
    gridlines: c.gridlines === GRIDLINES[0] ? null : c.gridlines,
    ends: endsIn(c.ends),
    secondEnds: endsIn(c.secondEnds),
    alt: c.alt,
  };
}

export function chartsLayout(model: WorkbookModel, form?: GuideForm): ChartsLayout {
  const lines: string[] = guideText(CHARTS_HEAD, form);
  const entries: ChartLine[] = [];
  for (const sheet of model.sheets) {
    if (sheet.charts.length === 0) continue;
    lines.push(`## ${sheet.name}`);
    for (const c of sheet.charts) {
      const parts = partsOf(c);
      const text =
        parts === null
          ? `chart ${c.n}: kept as it is (${c.plots.join(", ")}): ${c.why ?? "the chart writer cannot change it"}`
          : chartText(c.n, parts);
      lines.push(text);
      entries.push({
        sheet: sheet.name,
        n: c.n,
        key: `${sheet.name}!${c.n}`,
        line: lines.length,
        text,
        parts,
      });
    }
  }
  if (entries.length === 0) lines.push("(no charts)");
  const tables = (name: string): readonly ChartTable[] => {
    const sheet = model.sheets.find((x) => x.name === name);
    return sheet === undefined ? [] : chartTables(model, sheet);
  };
  return { text: `${lines.join("\n")}\n`, tables, lines: new Map(entries.map((e) => [e.key, e] as const)) };
}
