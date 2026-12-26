// The points of a series that a chart draws in a look of their own (c:dPt), by their number: a bar picked out in another
// colour than the rest.
import { attr, int, kid, kids } from "../sml/xml.ts";
import { elementRange } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { ChartLabel, ChartSeries } from "./model.ts";
import { CHART } from "./read.ts";

const sourceOf = (t: XmlTokens, el: number | undefined): string | null => {
  if (el === undefined) return null;
  const { from, to } = elementRange(t, el);
  return t.source.slice(from, to);
};

/** The look of each point that has one of its own, other than its series', as the part writes it. */
export function pointLooks(t: XmlTokens, s: ChartSeries): Map<number, string> {
  const own = sourceOf(t, kid(t, s.el, "spPr", CHART));
  return new Map(
    kids(t, s.el, "dPt", CHART).flatMap((d) => {
      const idx = kid(t, d, "idx", CHART);
      const [point, look] = [idx === undefined ? null : int(attr(t, idx, "val")), sourceOf(t, kid(t, d, "spPr", CHART))];
      return point === null || look === null || look === own ? [] : [[point, look] as const];
    }),
  );
}

/** Whether a label's text was typed whole: one with a field in it takes the chart's own value or name there. */
export const isTyped = (t: XmlTokens, { text }: ChartLabel): boolean => text.from !== "cell" && !/<(?:\w+:)?fld[\s>]/u.test(sourceOf(t, text.el) ?? "");
