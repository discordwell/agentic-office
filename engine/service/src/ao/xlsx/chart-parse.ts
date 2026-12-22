// A chart's line of charts.md read into its parts (charts.ts writes it), in the forms people type as well as the folder's
// own: `column chart`, `stacked bar`, the cells as a series and categories, as `of B3:B6 by A3:A6` or as one block, and
// each part with or without a colon.
import { runTogether } from "@agentic-office/contracts/marks";
import type { ChartKind, ChartStack } from "@agentic-office/types";
import { LEGEND_WORDS } from "../../core/charts/index.ts";
import { asksStart, seriesAsks } from "../chart-series-asks.ts";
import { endsOf, endsText, isGridlines, parted, settingOf, unquoted, type Setting } from "../chart-settings.ts";
import { isRange, rangesIn, spread } from "./chart-ranges.ts";
import { keyOf, KINDS, LABELLED, LABEL_WORDS, STACK_WORDS, type ChartParts, type ChartSeries } from "./charts.ts";

/** A kind that names two, as `combo`, `column+line` or `column and line`. */
const COMBINED = /^chart(?: \d+)?: (?:combo|combination|combined|mixed|(?:column|bar|line|area)s?(?: ?[+&/-] ?| and | with )(?:a )?(?:column|bar|line|area))/iu;
/** A chart's kind as a line names it, and how its series stack where the kind says so: `stacked column chart`. */
const KIND = /^(?:(clustered|stacked|(?:100 ?%|percent) stacked) )?([a-z]+?)s?(?: (?:chart|graph|plot))?(?=$|[\s,:])/u;

/** The kind a line's words start with, its stacking and the words after it; null for none. */
function kindIn(words: string): { readonly kind: ChartKind; readonly stack: ChartStack | null; readonly rest: string } | null {
  const m = KIND.exec(words);
  const kind = KINDS.find((k) => k === m?.[2]);
  if (m === null || kind === undefined) return null;
  const stack = m[1] === undefined || m[1] === "clustered" ? null : m[1] === "stacked" ? "stacked" : "percent";
  return { kind, stack, rest: words.slice(m[0].length).replace(/^[,:]/u, "").trim() };
}

/** Why a line's first words name no kind, with what to write. */
function noKind(words: string, line: string): string {
  const kinds = `${KINDS.slice(0, -1).join(", ")} or ${KINDS.at(-1) ?? ""}`;
  const title = /^"[^"]*"/u.exec(words)?.[0];
  if (title !== undefined) return `a chart line names its kind before its title: write \`chart: column ${title}\`, or ${kinds}`;
  const word = /^[^\s·]*/u.exec(words)?.[0] ?? "";
  const more = COMBINED.test(line) ? "; a line among columns is a `column` chart whose series is written `series C2:C9 named C1, as line`" : "";
  return word === "" ? `a chart line names its kind: write ${kinds}` : `"${word}" is no kind of chart: write ${kinds}${more}`;
}

/** The title a line's first part starts with, and the words after it, which are parts of the line. */
function titled(first: string): { readonly title: string | null; readonly more: string } {
  const quoted = /^("[^"]*"|untitled|none)(?=$|[\s,:])[\s,:]*(.*)$/u.exec(first);
  if (quoted !== null) return { title: unquoted(quoted[1] ?? ""), more: quoted[2] ?? "" };
  if (first === "" || rangesIn(first) !== null) return { title: null, more: first };
  // Words with no quotes are the title, up to the cells it is drawn of.
  const of = /^(.+?) ((?:of|from) .+)$/u.exec(first);
  return of !== null && rangesIn(of[2] ?? "") !== null ? { title: of[1] ?? "", more: of[2] ?? "" } : { title: first, more: "" };
}

/** A chart line's number (null for a new one) and parts, or why it reads as none. */
export function parseChart(line: string): { n: number | null; parts: ChartParts } | string {
  const m = /^chart(?: (\d+))? ?: *(.*)$/u.exec(line.trim());
  if (m === null) return 'a chart line starts `chart: column "Title"`, or `chart 1: column "Title"` for one that stands';
  const [, number, words = ""] = m;
  const named = kindIn(words);
  if (named === null) return noKind(words, line);
  const [head = "", ...rest] = parted(` ${named.rest}`, " · ");
  const { title, more } = titled(head.trim());
  const parts: Draft = {
    kind: named.kind,
    title,
    at: null,
    categories: null,
    series: [],
    axes: null,
    second: null,
    numberFormat: null,
    legend: null,
    labels: null,
    stack: named.stack,
    firstAt: null,
    labelled: false,
    gridlines: null,
    ends: null,
    secondEnds: null,
    alt: null,
    blocks: [],
  };
  for (const seg of [more, ...rest].map((x) => x.trim())) {
    if (seg === "") continue;
    const why = takeParts(parts, seg);
    if (why !== null) return why;
  }
  const { blocks, ...read } = parts;
  const cells = spread(read, blocks);
  if (typeof cells === "string") return cells;
  return { n: number === undefined ? null : Number(number), parts: { ...read, ...cells } };
}

type Draft = { -readonly [K in keyof ChartParts]: ChartParts[K] } & {
  /** Ranges given for the whole chart, `of A2:C6`, its categories and series in one. */
  blocks: string[];
};

/** What a part with nothing after its name is written with. */
const EMPTY: Readonly<Record<string, string>> = {
  at: "at H2:N18",
  categories: "categories A2:A9",
  series: "series B2:B9 named B1",
  axes: 'axes "Month" / "Sales"',
  "values as": "values as #,##0",
  "value axis": "value axis 0 to 100",
  legend: "legend bottom",
  title: 'title "Sales"',
};

const PARTS = "at, categories, series, title, axes, values as, value axis, gridlines, legend, labels, data labels, stacked, 100% stacked, first at top, first at bottom, alt";

const copyOf = (parts: Draft): Draft => ({ ...parts, blocks: [...parts.blocks] });
/** Whether a part goes on after the one range it takes, `at F2:M18 legend none`. */
const goesOn = (seg: string): boolean => isRange(/^(?:at|categories):? +([^\s,]+) +\S/u.exec(seg)?.[1] ?? "");

/** Takes what stands between two dots of a chart line: a part, else the parts it runs together, `by A2:A5 at F2:M18`. */
function takeParts(parts: Draft, seg: string): string | null {
  const takes = (x: string): boolean => !goesOn(x) && takePart(copyOf(parts), x) === null;
  const each = takes(seg) ? null : runTogether(seg, (x) => (takes(x) ? [x] : null));
  return (each ?? [seg]).map((x) => takePart(parts, x)).find((x) => x !== null) ?? null;
}

/** Takes a part of a chart line into its draft; why it reads as none, or null. */
function takePart(parts: Draft, seg: string): string | null {
  const bare = /^([a-z ]+?):?$/u.exec(seg)?.[1] ?? "";
  if (EMPTY[bare] !== undefined) return `\`${bare}\` has nothing after it: write \`${EMPTY[bare]}\`, or leave the part out`;
  const [, word = "", value = ""] = /^(at|categories|series):? +(.*)$/u.exec(seg) ?? [];
  const last = parts.series.at(-1);
  const more = seriesAsks(seg);
  const whole = Object.keys(more.asks).join() === "labels";
  if (last !== undefined && more.left === "" && !whole)
    parts.series = [...parts.series.slice(0, -1), { ...last, asks: { ...last.asks, ...more.asks } }];
  else if (word === "at") parts.at = value.trim();
  else if (word === "categories") parts.categories = unquoted(value) === "" ? null : unquoted(value);
  else if (word === "series") return takeSeries(parts, value.trim());
  else {
    const why = takeCells(parts, seg);
    return why === undefined ? takeSetting(parts, seg) : why;
  }
  return null;
}

/** Series given on one part: one with its name and words, or several ranges, `B3:B6, C3:C6`. */
function takeSeries(parts: Draft, value: string): string | null {
  const several = rangesIn(value)?.values ?? [];
  const read = several.length > 1 ? several.map((values) => ({ values, name: null, asks: {} })) : [seriesPart(value)];
  const why = read.find((s) => typeof s === "string");
  if (typeof why === "string") return why;
  parts.series = [...parts.series, ...read.filter((s) => typeof s !== "string")];
  return null;
}

/** Cells given in a person's words: `of B3:B6 by A3:A6`, `data A2:C6`, `values B3:B6`, `x A3:A6`; undefined for no such part. */
function takeCells(parts: Draft, seg: string): string | null | undefined {
  const values = /^(?:y|y values|values):? +(?=\S)(.*)$/u.exec(seg)?.[1] ?? "";
  if (isRange(values.split(/[\s,]/u)[0] ?? "")) return takeSeries(parts, values);
  const cells = rangesIn(seg);
  if (cells === null) return undefined;
  if (cells.categories !== null) parts.categories = cells.categories;
  if (cells.block) parts.blocks.push(...cells.values);
  else parts.series = [...parts.series, ...cells.values.map((v) => ({ values: v, name: null, asks: {} }))];
  return null;
}

function takeSetting(parts: Draft, seg: string): string | null {
  const set = settingOf(seg);
  if (set === null) return `"${seg}" is no part of a chart line: ${PARTS}`;
  const look = setPart(parts, set, seg);
  if (typeof look === "string") return look;
  Object.assign(parts, look);
  return null;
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
  if (/ named$/u.test(value)) return `"series ${value}" says no name: write its cell, \`named B1\`, or its words, \`named "Sales"\``;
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

/** The part of its line a setting is, or why its value is none. */
function setPart(parts: ChartParts, { key, value }: Setting, seg: string): Partial<ChartParts> | string {
  const axes = parts.axes ?? { categories: null, values: null };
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
    case "axes":
      return axesPart(value);
    case "category axis title":
      return { axes: { ...axes, categories: unquoted(value) } };
    case "value axis title":
      return { axes: { ...axes, values: unquoted(value) } };
    case "second value axis title":
      return { second: unquoted(value) };
    case "labels": {
      const at = keyOf(LABEL_WORDS, value);
      return at === undefined
        ? `"${seg}": the category axis's labels sit ${Object.values(LABEL_WORDS).join(", ")}; \`${LABELLED}\` writes each point's value at it`
        : { labels: at };
    }
    case "stacked":
      return { stack: keyOf(STACK_WORDS, value) ?? null };
    case "first at":
      return { firstAt: value === "top" ? "top" : "bottom" };
    case "alt":
      return unquoted(value) === ""
        ? `"${seg}": write what the chart says, \`alt "Sales fell in May"\`, or leave the part out for none`
        : { alt: unquoted(value) };
  }
}
