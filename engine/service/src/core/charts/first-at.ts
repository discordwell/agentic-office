// The end a bar chart draws its first category's bar at, read and written in place for a worksheet's chart and a slide's
// alike: the top where its category axis runs maxMin and the value axis crosses it at its maximum, so the values stay at
// the bottom; else the bottom, as an application draws one that says nothing (ECMA-376 21.2.2.130).
import type { ChartFirstAt } from "@agentic-office/types";
import { CHART } from "../sml/strict.ts";
import { attr, kid } from "../sml/xml.ts";
import { attributesOf, childElements, elementRange, tagName } from "../xml/access.ts";
import type { XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { ChartRead } from "./model.ts";

/** A bar chart's end for its first category; null for a chart that draws no lying bars. */
export function firstAtOf(t: XmlTokens, read: ChartRead): ChartFirstAt | null {
  const lying = read.plots.some((p) => p.local.startsWith("bar") && val(t, kid(t, p.el, "barDir", CHART)) === "bar");
  if (!lying) return null;
  const across = read.axes.find((a) => a.kind === "category" || a.kind === "date");
  const scaling = across === undefined ? undefined : kid(t, across.el, "scaling", CHART);
  return val(t, scaling === undefined ? undefined : kid(t, scaling, "orientation", CHART)) === "maxMin" ? "top" : "bottom";
}

const val = (t: XmlTokens, el: number | undefined): string | undefined => (el === undefined ? undefined : attr(t, el, "val"));

/** The child `local` of `el` given the c:val `to`; none where it has no such child, or one that states no value. */
function set(t: XmlTokens, el: number, local: string, to: string): XmlSplice[] {
  const k = kid(t, el, local, CHART);
  const a = k === undefined ? undefined : attributesOf(t, k).find((x) => x.name === "val");
  return a === undefined ? [] : [{ from: a.valueStart, to: a.valueEnd, text: to }];
}

/** The splices that put a bar chart's first category at `at`, along its category axis `across` and value axis `up`. */
export function firstAtSplices(t: XmlTokens, across: number, up: number | undefined, at: ChartFirstAt): XmlSplice[] {
  const crossing = up === undefined ? [] : set(t, up, "crosses", at === "top" ? "max" : "autoZero");
  const scaling = kid(t, across, "scaling", CHART);
  if (scaling === undefined) return crossing;
  const orientation = at === "top" ? "maxMin" : "minMax";
  const stated = set(t, scaling, "orientation", orientation);
  if (stated.length > 0) return [...stated, ...crossing];
  // A scaling that states no orientation runs minMax; its orientation goes first among its children.
  const text = `<c:orientation xmlns:c="${CHART}" val="${orientation}"/>`;
  const first = childElements(t, scaling)[0];
  const name = tagName(t, scaling);
  const from = first === undefined ? 0 : elementRange(t, first).from;
  const put = first === undefined ? { ...elementRange(t, scaling), text: `<${name}>${text}</${name}>` } : { from, to: from, text };
  return [put, ...crossing];
}
