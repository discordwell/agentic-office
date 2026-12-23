// A chart's summary, read from the chart part's type element, title and caches without parsing the chart model, so
// the view can say what the chart is while the part stays byte-identical: "chart, clustered column, 'Fee revenue by
// year', 2 series × 4 categories".
import { childElements, localName, tagName, textContent } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { A, attr, CHART, CHART_EX, descendants, int, isEl, kid } from "./xml.ts";

const TYPES: Readonly<Record<string, string>> = {
  lineChart: "line",
  line3DChart: "3-D line",
  pieChart: "pie",
  pie3DChart: "3-D pie",
  doughnutChart: "doughnut",
  ofPieChart: "pie of pie",
  areaChart: "area",
  area3DChart: "3-D area",
  scatterChart: "scatter",
  radarChart: "radar",
  bubbleChart: "bubble",
  stockChart: "stock",
  surfaceChart: "surface",
  surface3DChart: "3-D surface",
};

function barName(t: XmlTokens, el: number, three: boolean): string {
  const dir = kid(t, el, "barDir", CHART);
  const grouping = kid(t, el, "grouping", CHART);
  const shape = dir !== undefined && attr(t, dir, "val") === "bar" ? "bar" : "column";
  const g = grouping === undefined ? "clustered" : (attr(t, grouping, "val") ?? "clustered");
  const words: Readonly<Record<string, string>> = {
    clustered: "clustered",
    stacked: "stacked",
    percentStacked: "100% stacked",
    standard: "",
  };
  return [three ? "3-D" : "", words[g] ?? g, shape].filter((w) => w !== "").join(" ");
}

function titleOf(t: XmlTokens, chart: number): string | null {
  const title = kid(t, chart, "title", CHART);
  if (title === undefined) return null;
  const runs = descendants(t, title, "t", A).map((r) => textContent(t, r));
  if (runs.length > 0) return runs.join("");
  const v = descendants(t, title, "v", CHART)[0];
  return v === undefined ? null : textContent(t, v);
}

function categories(t: XmlTokens, series: readonly number[]): number | null {
  const first = series[0];
  const cat =
    first === undefined ? undefined : (kid(t, first, "cat", CHART) ?? kid(t, first, "xVal", CHART));
  const count = cat === undefined ? undefined : descendants(t, cat, "ptCount", CHART)[0];
  return count === undefined ? null : int(attr(t, count, "val"));
}

function exSummary(t: XmlTokens): string {
  const series = descendants(t, t.root, "series", CHART_EX);
  const layout = series.map((s) => attr(t, s, "layoutId")).find((l) => l !== undefined);
  return ["chart", layout ?? "chart", `${series.length} series`].join(", ");
}

/** Whether a chart's ground is set to no fill; one that says nothing of it has what its style gives. */
export function isUnfilled(t: XmlTokens): boolean {
  const own = kid(t, t.root, "spPr", CHART);
  return own !== undefined && kid(t, own, "noFill", A) !== undefined;
}

/** The summary of a chart part, or of a chartex part. */
export function chartSummary(t: XmlTokens): string {
  if (isEl(t, t.root, "chartSpace", CHART_EX)) return exSummary(t);
  const chart = kid(t, t.root, "chart", CHART);
  const plot = chart === undefined ? undefined : kid(t, chart, "plotArea", CHART);
  const kinds =
    plot === undefined
      ? []
      : childElements(t, plot).filter((c) => localName(tagName(t, c)).endsWith("Chart"));
  const names = kinds.map((k) => {
    const n = localName(tagName(t, k));
    return n === "barChart" || n === "bar3DChart"
      ? barName(t, k, n === "bar3DChart")
      : (TYPES[n] ?? n);
  });
  const series = kinds.flatMap((k) => childElements(t, k).filter((c) => isEl(t, c, "ser", CHART)));
  const title = chart === undefined ? null : titleOf(t, chart);
  const cats = categories(t, series);
  const shape = `${series.length} series${cats === null ? "" : ` × ${cats} categories`}`;
  return [
    "chart",
    names.join(" and ") || "chart",
    ...(title === null ? [] : [`'${title}'`]),
    shape,
  ].join(", ");
}
