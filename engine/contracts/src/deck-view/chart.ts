// A chart piece's lines under its piece line: its categories, each series' values, its axis titles and legend,
// and whether its points are what its workbook holds. A capped list says what it left out.
import type { ChartDataView, ChartView } from "../deck/chart-view.ts";

const q = (s: string): string => `"${s}"`;
const joined = (xs: readonly string[]): string =>
  xs.map((x) => (x === "" ? "(empty)" : x)).join(" · ");

/** "categories: North · Central", or with a cap "categories (20, the first 12): …". */
function listLine(head: string, shown: readonly string[], count: number): string {
  const cap = count > shown.length ? ` (${count}, the first ${shown.length})` : "";
  return `${head}${cap}: ${shown.length === 0 ? "none" : joined(shown)}`;
}

const AXIS: Readonly<Record<ChartView["axes"][number]["axis"], string>> = {
  category: "categories",
  value: "values",
  date: "dates",
  series: "series",
};

function axesLine(c: ChartView): string {
  const titled = c.axes.filter((a) => a.title !== null);
  const titles =
    c.axes.length === 0
      ? null
      : titled.length === 0
        ? "axis titles: none"
        : `axis titles: ${titled.map((a) => `${AXIS[a.axis]} ${q(a.title ?? "")}`).join(", ")}`;
  const legend = c.legend === null ? "no legend" : `legend: ${c.legend}`;
  const labelled = c.labelled === true ? " · each point labelled with its value" : "";
  return `${titles === null ? legend : `${titles} · ${legend}`}${labelled}`;
}

function dataLine(d: ChartDataView): string {
  switch (d.from) {
    case "embedded":
      return d.differs.length === 0
        ? "data: its embedded workbook holds these points"
        : `⚑ data: its embedded workbook differs from these points: ${d.differs.join("; ")}`;
    case "linked":
      return `data: in a workbook outside this file (${d.target}); these are its last saved points`;
    case "none":
      return "data: no workbook, only these points";
    case "unreadable":
      return `data: its embedded workbook does not open: ${d.why}`;
  }
}

/** The chart's lines, each at `indent`; a receipt names each series' colour, `colours[i]`. */
export function chartLines(
  c: ChartView,
  indent: string,
  colours: readonly string[] = [],
): string[] {
  if (c.readOnly !== null) return [`${indent}not read: ${c.readOnly}`];
  const series = c.series.map((s, i) => {
    const head = s.name === null ? "series" : `series ${q(s.name)}`;
    const colour = colours[i] === undefined ? "" : ` · colour: ${colours[i]}`;
    const labels =
      s.labels.length === 0
        ? ""
        : ` · labels: ${s.labels.map((l) => `point ${l.point} ${q(l.text)}`).join(", ")}`;
    return `${indent}${listLine(head, s.values, Math.max(s.count, s.values.length))}${labels}${colour}`;
  });
  return [
    `${indent}${listLine("categories", c.categories, Math.max(c.categoryCount, c.categories.length))}`,
    ...series,
    ...(c.moreSeries > 0 ? [`${indent}and ${c.moreSeries} more series`] : []),
    `${indent}${axesLine(c)}`,
    `${indent}${dataLine(c.data)}`,
  ];
}
