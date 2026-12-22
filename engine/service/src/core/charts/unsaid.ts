// The settings of a chart that its part leaves unsaid and Office reads as on where it wrote the file itself since 2010:
// an axis with no c:delete is deleted, a title or a legend with no c:overlay lies over the plot (ECMA-376 Part 1, 21.2:
// each is optional, and the default of its val is true). Office 2007 left them out where they were off.
import { kid } from "../sml/xml.ts";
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
}

export function unsaidIn(t: XmlTokens, read: ChartRead): Unsaid {
  const chart = kid(t, t.root, "chart", CHART);
  const none = (holder: number | undefined, name: string, setting: string): boolean => {
    const el = holder === undefined ? undefined : kid(t, holder, name, CHART);
    return el !== undefined && kid(t, el, setting, CHART) === undefined;
  };
  const gone = read.axes.filter((a) => kid(t, a.el, "delete", CHART) === undefined);
  return {
    axes: gone.length,
    of: read.axes.length,
    title: none(chart, "title", "overlay"),
    axisTitles: read.axes.some((a) => !a.deleted && !gone.includes(a) && none(a.el, "title", "overlay")),
    legend: none(chart, "legend", "overlay"),
  };
}
