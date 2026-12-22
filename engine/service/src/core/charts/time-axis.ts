// A category axis over times, or over days with hours. Left to choose for itself (c:auto 1, ECMA-376 Part 1), an
// application reads such cells as dates on an axis of days, whose least unit is a day: a day's hours fall on one place,
// a line runs up and down there and a day's columns stand one before another. An axis of categories (c:catAx with
// c:auto 0, Excel's Text axis) gives each cell a place of its own, labelled in the cells' format.
import { attr, bool, kid } from "../sml/xml.ts";
import { elementRange, tagName } from "../xml/access.ts";
import type { XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { ChartRead } from "./model.ts";
import { CHART } from "./read.ts";

/** What a c:dateAx holds and a c:catAx does not. */
const DAYS_ONLY = ["baseTimeUnit", "majorUnit", "majorTimeUnit", "minorUnit", "minorTimeUnit"];

/** The splices that give each of the chart's categories a place of its own; none where its axis was chosen by hand. */
export const hourAxisSplices = (t: XmlTokens, read: ChartRead): XmlSplice[] => ownPlaces(t, read, false);

/** An axis of days, chosen by hand or not, made one of names for categories that are dates no more. */
export const namesAxisSplices = (t: XmlTokens, read: ChartRead): XmlSplice[] =>
  ownPlaces(t, { ...read, axes: read.axes.filter((a) => a.kind === "date") }, true);

function ownPlaces(t: XmlTokens, read: ChartRead, always: boolean): XmlSplice[] {
  return read.axes.flatMap(({ kind, el }) => {
    const auto = kid(t, el, "auto", CHART);
    const chosen = !always && auto !== undefined && !bool(attr(t, auto, "val"), true);
    if (chosen || t.pair[el] === el || (kind !== "date" && kind !== "category") || kid(t, el, "crossBetween", CHART) !== undefined)
      return [];
    const name = tagName(t, el);
    const p = name.slice(0, name.length - (kind === "date" ? "dateAx" : "catAx").length);
    const own = `<${p}auto val="0"/>`;
    const slot = ["crosses", "crossesAt", "crossAx"].map((k) => kid(t, el, k, CHART)).find((k) => k !== undefined);
    const to = slot === undefined ? undefined : elementRange(t, slot).to;
    const set =
      auto !== undefined ? [{ ...elementRange(t, auto), text: own }] : to === undefined ? [] : [{ from: to, to, text: own }];
    return kind === "date" ? [...set, ...asCategories(t, el, `${p}catAx`)] : set;
  });
}

/** A c:dateAx made a c:catAx named `name`, its units of days gone. */
function asCategories(t: XmlTokens, el: number, name: string): XmlSplice[] {
  const [open, close] = [t.start[el] ?? 0, t.start[t.pair[el] ?? el] ?? 0];
  return [
    { from: open + 1, to: t.nameEnd[el] ?? 0, text: name },
    { from: close + 2, to: t.nameEnd[t.pair[el] ?? el] ?? 0, text: name },
    ...DAYS_ONLY.flatMap((k) => {
      const c = kid(t, el, k, CHART);
      return c === undefined ? [] : [{ ...elementRange(t, c), text: "" }];
    }),
  ];
}
