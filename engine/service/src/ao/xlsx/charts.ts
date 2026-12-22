// A workbook's charts.md: per sheet, a chart a line in its parts, `chart 1: column "Q3 by depot" · at J3:Q17 ·
// categories A4:A9 · series C4:C9 named C3 · axes "Depot" / "Deliveries"`. A changed line is an edit of that chart, a
// removed one deletes it, and a `chart:` line with no number adds one. A chart the writer cannot change is a line of
// its own kind, kept as it is. A legend, the category labels' place, each point's value and the alternative text are
// parts in Excel's words: sheet.chart's wire has none of them for a chart it changes, so a save lays them on the parsed
// op (diff-charts.ts, edits.ts).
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
import { asksOf, asksStart, asksWords, seriesAsks, type SeriesAsks } from "../chart-series-asks.ts";
import { endsOf, endsText, GRIDLINES, isGridlines, settingOf, type Setting } from "../chart-settings.ts";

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
/** A kind that names two, as `combo`, `column+line` or `column and line`. */
const COMBINED = /^chart(?: \d+)?: (?:combo|combination|combined|mixed|(?:column|bar|line|area)s?(?: ?[+&/-] ?| and | with )(?:a )?(?:column|bar|line|area))/iu;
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
  return { text: `${lines.join("\n")}\n`, lines: new Map(entries.map((e) => [e.key, e] as const)) };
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
  if (kind === undefined) return `"${m[2] ?? ""}" is no kind of chart: write ${KINDS.slice(0, -1).join(", ")} or ${KINDS.at(-1) ?? ""}${COMBINED.test(line) ? "; a line among columns is a `column` chart whose series is written `series C2:C9 named C1, as line`" : ""}`;
  const [first = "", ...rest] = parted(m[3] ?? "", " · ");
  const parts: Draft = {
    kind,
    title: unquoted(first),
    at: null,
    categories: null,
    series: [],
    axes: null,
    second: null,
    numberFormat: null,
    legend: null,
    labels: null,
    stack: null,
    firstAt: null,
    labelled: false,
    gridlines: null,
    ends: null,
    secondEnds: null,
    alt: null,
  };
  for (const seg of rest) {
    const why = takePart(parts, seg.trim());
    if (why !== null) return why;
  }
  return { n: m[1] === undefined ? null : Number(m[1]), parts };
}

type Draft = { -readonly [K in keyof ChartParts]: ChartParts[K] };

/** Takes a part of a chart line into its draft; why it reads as none, or null. */
function takePart(parts: Draft, seg: string): string | null {
  const [word = "", ...tail] = seg.split(" ");
  const value = tail.join(" ").trim();
  const stack = keyOf(STACK_WORDS, seg);
  const last = parts.series.at(-1);
  const more = seriesAsks(seg);
  const whole = Object.keys(more.asks).join() === "labels";
  if (last !== undefined && more.left === "" && seg !== "" && !whole)
    parts.series = [...parts.series.slice(0, -1), { ...last, asks: { ...last.asks, ...more.asks } }];
  else if (stack !== undefined) parts.stack = stack;
  else if (word === "first" && (value === "at top" || value === "at bottom"))
    parts.firstAt = value === "at top" ? "top" : "bottom";
  else if (word === "at") parts.at = value;
  else if (word === "categories") parts.categories = unquoted(value);
  else if (word === "series") {
    const s = seriesPart(value);
    if (typeof s === "string") return s;
    parts.series = [...parts.series, s];
  } else {
    const look = word.replace(/:$/u, "") === "axes" ? axesPart(value) : lookPart(word.replace(/:$/u, ""), value, seg);
    if (typeof look === "string") return look;
    Object.assign(parts, look);
  }
  return null;
}

/** The words of `s` parted at each `by` outside quotes; `marks` are what quotes them. */
function parted(s: string, by: string, marks = '"'): string[] {
  let mark = "";
  for (let k = 0; k < s.length; k++) {
    const c = s[k] ?? "";
    if (mark !== "") mark = c === mark ? "" : mark;
    else if (s.startsWith(by, k)) return [s.slice(0, k), ...parted(s.slice(k + by.length), by, marks)];
    else if (marks.includes(c)) mark = c;
  }
  return [s];
}

/** An `axes` part's titles, the second value axis's the third, or why it reads as none. */
function axesPart(value: string): Pick<ChartParts, "axes" | "second"> | string {
  const given = parted(value, " / ");
  const titles = given.length > 1 ? given : [...given, ""];
  const [categories = null, values = null, second = null] = titles.map(unquoted);
  if (![categories, values, second].includes("")) return { axes: { categories, values }, second };
  const fixed = titles.map((x) => (unquoted(x) === "" ? "none" : x.trim())).join(" / ");
  return `"axes ${value}": an axis title has words, or is none: write \`axes ${fixed}\``;
}

/** A series part's cells, name and asks, `D2:D9 named "Net", as line, on second axis`, or why it reads as none. */
function seriesPart(value: string): ChartSeries | string {
  const [cells = "", ...named] = parted(value, " named ", `"'`);
  const name = named.length === 0 ? null : named.join(" named ").trim();
  const shown = /^"[^"]*"/u.exec(name ?? "")?.[0];
  const end = shown?.length ?? asksStart(name ?? cells);
  const asked = seriesAsks((name ?? cells).slice(end));
  const early = name === null ? "" : cells.slice(asksStart(cells));
  const before = seriesAsks(early);
  const left = [before.left, asked.left].filter((x) => x !== "").join(" ");
  if (left !== "")
    return `"series ${value}": "${left}" asks nothing of a series: after its cells and name write \`, as line\` or \`, on second axis\`, or put a name of several words in quotes`;
  const bare = (s: string): string => s.replace(/[\s,;]+$/u, "").trim();
  return {
    values: bare(name === null ? cells.slice(0, end) : cells.slice(0, cells.length - early.length)),
    name: name === null ? null : bare(name.slice(0, end)),
    asks: { ...before.asks, ...asked.asks },
  };
}

/** What a part that sets something of the chart beside its data sets, or why it reads as none. */
function lookPart(word: string, value: string, seg: string): Partial<ChartParts> | string {
  if (word === "alt") {
    const alt = unquoted(value);
    return alt === ""
      ? `"alt ${value}": write what the chart says, \`alt "Sales fell in May"\`, or leave the part out for none`
      : { alt };
  }
  if (word === "labels") {
    const at = keyOf(LABEL_WORDS, value);
    return at === undefined
      ? `"labels ${value}": the category axis's labels sit ${Object.values(LABEL_WORDS).join(", ")}; \`${LABELLED}\` writes each point's value at it`
      : { labels: at };
  }
  const set = settingOf(seg);
  return set === null
    ? `"${seg}" is no part of a chart line: at, categories, series, axes, values as, value axis, gridlines, legend, labels, data labels, stacked, 100% stacked, first at top, first at bottom, alt`
    : setPart(set, seg);
}

const AXES_FORM = "an axis' title is a part of `axes \"Month\" / \"Sales\"`, the category axis's first, the value axis's next, and the second value axis's third";

/** The part a setting is, or why its value is none. */
function setPart({ key, value }: Setting, seg: string): Partial<ChartParts> | string {
  switch (key) {
    case "legend": {
      const at = value === "none" ? "none" : keyOf(LEGEND_WORDS, value);
      return at === undefined ? `"${seg}": a legend sits ${Object.values(LEGEND_WORDS).join(", ")}, or none` : { legend: at };
    }
    case "gridlines":
      return isGridlines(value) ? { gridlines: value } : `"${seg}" is no part of a chart line: gridlines run from the values, the categories, both or none, as \`gridlines none\``;
    case "data labels":
      return value === "on" || value === "none"
        ? { labelled: value === "on" }
        : `"${seg}": \`${LABELLED}\` writes each point's value at it, and \`no ${LABELLED}\` takes them off`;
    case "value axis":
    case "second value axis": {
      const ends = endsOf(value);
      if (typeof ends === "string") return `"${seg}": ${ends}`;
      const text = ends.min === null && ends.max === null ? null : endsText(ends.min, ends.max);
      return key === "value axis" ? { ends: text } : { secondEnds: text };
    }
    case "number format":
      return { numberFormat: value };
    case "title":
      return { title: unquoted(value) };
    default:
      return `"${seg}": ${AXES_FORM}`;
  }
}
