// The settings of a chart that its part leaves unsaid: an axis with no c:delete, a title or a legend with no c:overlay.
// Each may be left out, and the default of its val is true (ECMA-376 Part 1, 21.2), so a reader is free to take one that is
// not there as on, which draws no axis and lays the title and the legend over the plot.
import { attr, bool, descendants, kid } from "../sml/xml.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { ChartRead } from "./model.ts";
import { CHART } from "./read.ts";

export interface Unsaid {
  /** Its axes with no c:delete, and how many it has. */
  readonly axes: number;
  readonly of: number;
  /** Its own title, the titles of axes that are drawn, and its legend, each with no c:overlay. */
  readonly title: boolean;
  readonly axisTitles: boolean;
  readonly legend: boolean;
  /** Its legend is said to lie over the plot, and nobody set a place for it or for the plot. */
  readonly legendOn: boolean;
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
  return {
    axes: gone.length,
    of: read.axes.length,
    title: none(chart, "title", "overlay"),
    axisTitles: read.axes.some((a) => !a.deleted && !gone.includes(a) && none(a.el, "title", "overlay")),
    legend: none(chart, "legend", "overlay"),
    legendOn: !placed && overlay !== undefined && bool(attr(t, overlay, "val"), true),
  };
}
