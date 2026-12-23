// The settings of a chart that its part leaves unsaid: an axis with no c:delete, a title or a legend with no c:overlay.
// Each may be left out, and the default of its val is true (ECMA-376 Part 1, 21.2), so a reader is free to take one that is
// not there as on, which draws no axis and lays the title and the legend over the plot.
import { attr, bool, descendants, kid } from "../sml/xml.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { ChartRead } from "./model.ts";
import { CHART } from "./read.ts";

/** The axis its points stand along, the one that measures them, or one of a chart that has more than the two. */
export type AxisPlace = "x" | "y" | "more";

export interface Unsaid {
  /** Its axes with no c:delete, and how many it has. */
  readonly axes: number;
  readonly of: number;
  /** Its own title, the titles of its axes, but for one said to be off, and its legend, each with no c:overlay. */
  readonly title: boolean;
  readonly axisTitles: readonly AxisPlace[];
  readonly legend: boolean;
  /** Its legend is said to lie over the plot, and nobody set a place for it or for the plot. */
  readonly legendOn: boolean;
  /** The settings its labels leave unsaid of what stands beside each value, and those of them that show something there. */
  readonly labels: { readonly unsaid: readonly LabelPart[]; readonly seen: readonly LabelPart[] };
}

/** What a data label can show beside its value, by the name of the setting. */
export type LabelPart = "showSerName" | "showCatName" | "showLegendKey" | "showPercent";
const PARTS: readonly LabelPart[] = ["showSerName", "showCatName", "showLegendKey", "showPercent"];
const SHOWS = [...PARTS, "showVal", "showBubbleSize"];
/** The kinds whose labels show a share. */
const SHARES = /^(?:pie|pie3D|ofPie|doughnut)Chart$/u;

/** What its labels leave unsaid: its series' own labels, or those of the plot they stand in, where they show anything. */
function labelsUnsaid(t: XmlTokens, read: ChartRead): Unsaid["labels"] {
  const found = read.series.map((s) => {
    const plot = read.plots[s.plot];
    const el = kid(t, s.el, "dLbls", CHART) ?? (plot === undefined ? undefined : kid(t, plot.el, "dLbls", CHART));
    const said = (name: string): boolean | null => {
      const k = el === undefined ? undefined : kid(t, el, name, CHART);
      return k === undefined ? null : bool(attr(t, k, "val"), true);
    };
    const unsaid = SHOWS.some((n) => said(n) === true) ? PARTS.filter((n) => said(n) === null) : [];
    return { unsaid, seen: unsaid.filter((n) => n !== "showPercent" || SHARES.test(plot?.local ?? "")) };
  });
  const of = (what: "unsaid" | "seen"): LabelPart[] => PARTS.filter((n) => found.some((f) => f[what].includes(n)));
  return { unsaid: of("unsaid"), seen: of("seen") };
}

export function unsaidIn(t: XmlTokens, read: ChartRead): Unsaid {
  const chart = kid(t, t.root, "chart", CHART);
  const none = (holder: number | undefined, name: string, setting: string): boolean => {
    const el = holder === undefined ? undefined : kid(t, holder, name, CHART);
    return el !== undefined && kid(t, el, setting, CHART) === undefined;
  };
  const legend = chart === undefined ? undefined : kid(t, chart, "legend", CHART);
  const overlay = legend === undefined ? undefined : kid(t, legend, "overlay", CHART);
  const area = chart === undefined ? undefined : kid(t, chart, "plotArea", CHART);
  const placed = [legend, area].some((el) => {
    const layout = el === undefined ? undefined : kid(t, el, "layout", CHART);
    return layout !== undefined && descendants(t, layout, "manualLayout", CHART).length > 0;
  });
  const gone = read.axes.filter((a) => kid(t, a.el, "delete", CHART) === undefined);
  const along = read.axes.find((a) => a.kind !== "value") ?? read.axes[0];
  return {
    axes: gone.length,
    of: read.axes.length,
    title: none(chart, "title", "overlay"),
    axisTitles: read.axes.filter((a) => (!a.deleted || gone.includes(a)) && none(a.el, "title", "overlay")).map((a) => (read.axes.length > 2 ? "more" : a === along ? "x" : "y")),
    legend: none(chart, "legend", "overlay"),
    labels: labelsUnsaid(t, read),
    legendOn: !placed && overlay !== undefined && bool(attr(t, overlay, "val"), true),
  };
}
