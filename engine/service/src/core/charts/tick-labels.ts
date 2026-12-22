// Where the names along a chart's axis across stand, its c:tickLblPos (ECMA-376 21.2.2.207), read and written in place
// for a worksheet's chart and a slide's alike: next to the axis, or at the low or high end of the values, where a bar
// below zero does not run over them.
import type { ChartTickLabels } from "@agentic-office/types";
import { CHART } from "../sml/strict.ts";
import { attr, kid } from "../sml/xml.ts";
import { attributesOf, childElements, elementRange, localName, tagName } from "../xml/access.ts";
import type { XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { ChartAxis, ChartRead } from "./model.ts";

/** An axis's children after its c:tickLblPos: crossAx is always there. */
const AFTER_LABELS = ["spPr", "txPr", "crossAx"];

/** The axis a chart of categories names them along; undefined for a pie or a scatter, or an axis not drawn. */
export const categoryAxis = (read: ChartRead): ChartAxis | undefined =>
  read.axes.find((a) => (a.kind === "category" || a.kind === "date") && !a.deleted);

/** Where the labels of the axis at `el` stand; next to it where it does not say. */
export function tickLabelsAt(t: XmlTokens, el: number): ChartTickLabels {
  const pos = kid(t, el, "tickLblPos", CHART);
  const at = pos === undefined ? undefined : attr(t, pos, "val");
  return at === "low" || at === "high" || at === "none" ? at : "nextTo";
}

/** The axis's c:tickLblPos set to `at`, its other children kept. */
export function tickLabelSplice(t: XmlTokens, el: number, at: ChartTickLabels): XmlSplice {
  const text = `<c:tickLblPos xmlns:c="${CHART}" val="${at}"/>`;
  const old = kid(t, el, "tickLblPos", CHART);
  const val = old === undefined ? undefined : attributesOf(t, old).find((a) => a.name === "val");
  if (val !== undefined) return { from: val.valueStart, to: val.valueEnd, text: at };
  if (old !== undefined) return { ...elementRange(t, old), text };
  const next = childElements(t, el).find((k) => AFTER_LABELS.includes(localName(tagName(t, k))));
  const from = next === undefined ? (t.start[t.pair[el] ?? el] ?? 0) : elementRange(t, next).from;
  return { from, to: from, text };
}
