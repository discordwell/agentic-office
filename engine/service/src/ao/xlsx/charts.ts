// A workbook's charts.md: per sheet, a chart a line in its parts, `chart 1: column "Q3 by depot" · at J3:Q17 ·
// categories A4:A9 · series C4:C9 named C3 · axes "Depot" / "Deliveries"`. A changed line is an edit of that chart, a
// removed one deletes it, and a `chart:` line with no number adds one. A chart the writer cannot change is a line of
// its own kind, kept as it is. A legend, the category labels' place, each point's value and the alternative text are
// parts in Excel's words: sheet.chart's wire has none of them for a chart it changes, so a save lays them on the parsed
// op (diff-charts.ts, edits.ts).
import {
  advice,
  fact,
  guideText,
  type GuideForm,
  type GuideLine,
} from "@agentic-office/contracts/folder";
import {
  formatA1,
  type ChartFirstAt,
  type ChartKind,
  type ChartLegendAt,
  type ChartStack,
  type ChartTickLabels,
} from "@agentic-office/types";
import { LEGEND_WORDS } from "../../core/charts/index.ts";
import type { ChartModel, WorkbookModel } from "../../core/sml/index.ts";

export interface ChartSeries {
  readonly values: string;
  readonly name: string | null;
}
export interface ChartParts {
  readonly kind: ChartKind;
  readonly title: string | null;
  readonly at: string | null;
  readonly categories: string | null;
  readonly series: readonly ChartSeries[];
  readonly axes: { readonly categories: string | null; readonly values: string | null } | null;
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
    '# `axes "Month" / "Sales"` (`none` for an axis with no title), `values as $#,##0` (the code its value axis and data labels draw in),',
  ),
  fact(
    "# `data labels` (each point's value written at it), `alt \"Sales fell in May\"` (what it says, for a reader who cannot see it),",
  ),
  fact(
    "# `legend bottom` (top, left, right, top right, none), `labels low` (the category axis's labels: low, high, none, next to axis),",
  ),
  fact(
    "# `stacked` or `100% stacked` (a column, bar or area chart's series one on another, so each stack is their total), `first at top` or `first at bottom` (the end a bar chart draws its first category's bar at; a new one, the top).",
  ),
  advice(
    "# A chart made to answer a question plots the measure the answer is about (the total or the rate quoted), not only",
  ),
  advice("# its parts, and its title gives the basis."),
];

/** The kinds a chart line names, in the order its guide lists them. */
const KINDS: readonly ChartKind[] = ["column", "bar", "line", "pie", "area", "scatter"];
/** Excel's words for an axis's label position, by the values the file holds. */
const LABEL_WORDS: Readonly<Record<ChartTickLabels, string>> = {
  nextTo: "next to axis",
  low: "low",
  high: "high",
  none: "none",
};
const STACK_WORDS: Readonly<Record<ChartStack, string>> = {
  stacked: "stacked",
  percent: "100% stacked",
};
const LABELLED = "data labels";
const keyOf = <K extends string>(words: Readonly<Record<K, string>>, word: string): K | undefined =>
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
  const legend = p.legend === "none" ? "none" : p.legend === null ? null : LEGEND_WORDS[p.legend];
  return [
    head,
    ...(p.at === null ? [] : [`at ${p.at}`]),
    ...(p.categories === null ? [] : [`categories ${p.categories}`]),
    ...p.series.map((s) => `series ${s.values}${s.name === null ? "" : ` named ${s.name}`}`),
    ...(p.axes === null ? [] : [`axes ${quoted(p.axes.categories)} / ${quoted(p.axes.values)}`]),
    ...(p.labelled ? [LABELLED] : []),
    ...(p.numberFormat === null ? [] : [`values as ${p.numberFormat}`]),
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

function partsOf(c: ChartModel): ChartParts | null {
  if (c.kind === null) return null;
  return {
    kind: c.kind,
    title: c.title,
    at: c.at === null ? null : formatA1(c.at, null),
    categories: plain(c.series[0]?.categories ?? null),
    series: c.series.flatMap((s) =>
      s.values === null ? [] : [{ values: plain(s.values) ?? "", name: plain(s.name) }],
    ),
    axes: c.axes,
    numberFormat: c.numberFormat,
    legend: legendOf(c.legend),
    labels: labelsOf(c.tickLabels),
    stack: c.stack,
    firstAt: c.firstAt,
    labelled: c.labelled,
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
  return { text: `${lines.join("\n")}\n`, lines: new Map(entries.map((e) => [e.key, e] as const)) };
}

/** The line's parts split on ` · ` outside quotes. */
function segments(line: string): string[] {
  const out: string[] = [];
  let [quotedNow, start] = [false, 0];
  for (let k = 0; k < line.length; k++) {
    if (line[k] === '"') quotedNow = !quotedNow;
    else if (!quotedNow && line.startsWith(" · ", k)) {
      out.push(line.slice(start, k));
      start = k + 3;
      k += 2;
    }
  }
  return [...out, line.slice(start)];
}

const unquoted = (s: string): string | null => {
  const t = s.trim();
  if (t === "none" || t === "untitled") return null;
  return t.startsWith('"') && t.endsWith('"') && t.length >= 2 ? t.slice(1, -1) : t;
};

/** A chart line's number (null for a new one) and parts, or why it reads as none. */
export function parseChart(line: string): { n: number | null; parts: ChartParts } | string {
  const m = /^chart(?: (\d+))?: (\S+)(?: (.*))?$/u.exec(line.trim());
  if (m === null) return 'a chart line starts `chart N: <kind> "Title"`';
  const kind = KINDS.find((k) => k === m[2]);
  if (kind === undefined) return `"${m[2] ?? ""}" is no kind of chart: write ${KINDS.slice(0, -1).join(", ")} or ${KINDS.at(-1) ?? ""}`;
  const [first = "", ...rest] = segments(m[3] ?? "");
  const parts: { -readonly [K in keyof ChartParts]: ChartParts[K] } = {
    kind,
    title: unquoted(first),
    at: null,
    categories: null,
    series: [],
    axes: null,
    numberFormat: null,
    legend: null,
    labels: null,
    stack: null,
    firstAt: null,
    labelled: false,
    alt: null,
  };
  for (const seg of rest) {
    const [word = "", ...tail] = seg.trim().split(" ");
    const value = tail.join(" ").trim();
    const look = lookPart(word, value);
    const stack = keyOf(STACK_WORDS, seg.trim());
    if (typeof look === "string") return look;
    if (look !== null) Object.assign(parts, look);
    else if (stack !== undefined) parts.stack = stack;
    else if (seg.trim() === LABELLED) parts.labelled = true;
    else if (word === "first" && (value === "at top" || value === "at bottom"))
      parts.firstAt = value === "at top" ? "top" : "bottom";
    else if (word === "at") parts.at = value;
    else if (word === "categories") parts.categories = unquoted(value);
    else if (word === "series") {
      const [values = "", name] = value.split(" named ");
      parts.series = [
        ...parts.series,
        { values: values.trim(), name: name === undefined ? null : name.trim() },
      ];
    } else if (word === "axes") {
      const [cat = "", val = ""] = value.split(" / ");
      parts.axes = { categories: unquoted(cat), values: unquoted(val) };
      if (parts.axes.categories === "" || parts.axes.values === "") {
        const fixed = [cat, val].map((x) => (unquoted(x) === "" ? "none" : x.trim())).join(" / ");
        return `"axes ${value}": an axis title has words, or is none: write \`axes ${fixed}\``;
      }
    } else if (word === "values" && tail[0] === "as") parts.numberFormat = tail.slice(1).join(" ");
    else
      return `"${seg.trim()}" is no part of a chart line: at, categories, series, axes, values as, legend, labels, data labels, stacked, 100% stacked, first at top, first at bottom, alt`;
  }
  return { n: m[1] === undefined ? null : Number(m[1]), parts };
}

/** A `legend`, `labels` or `alt` part's value, why it reads as none, or null for another part. */
function lookPart(
  word: string,
  value: string,
): Pick<ChartParts, "legend"> | Pick<ChartParts, "labels"> | Pick<ChartParts, "alt"> | string | null {
  if (word === "legend") {
    const at = value === "none" ? "none" : keyOf(LEGEND_WORDS, value);
    return at === undefined
      ? `"legend ${value}": a legend sits ${Object.values(LEGEND_WORDS).join(", ")}, or none`
      : { legend: at };
  }
  if (word === "alt") {
    const alt = unquoted(value);
    return alt === ""
      ? `"alt ${value}": write what the chart says, \`alt "Sales fell in May"\`, or leave the part out for none`
      : { alt };
  }
  if (word !== "labels") return null;
  const at = keyOf(LABEL_WORDS, value);
  return at === undefined
    ? `"labels ${value}": the category axis's labels sit ${Object.values(LABEL_WORDS).join(", ")}; \`${LABELLED}\` writes each point's value at it`
    : { labels: at };
}
