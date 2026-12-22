// A chart's series stacked, or side by side, written in its plot as Excel and PowerPoint write it (ECMA-376 Part 1):
// c:grouping stacked or percentStacked, and on a bar plot c:overlap 100, so each category's bars sit one on another.
// Side by side is clustered bars and standard areas and lines, with a stack's overlap taken off. A stacked bar's value
// labels take no place outside its end, which Excel refuses with the file.
import type { ChartStack } from "@agentic-office/types";
import { CHART } from "../sml/strict.ts";
import { kids as kidsOf } from "../sml/xml.ts";
import { attributesOf, childElements, elementRange, localName, tagName } from "../xml/access.ts";
import type { XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { insideSplices } from "./value-labels.ts";

export const GROUPING: Readonly<Record<ChartStack, string>> = {
  stacked: "stacked",
  percent: "percentStacked",
};
/** A bar plot's children after c:overlap. */
const AFTER_OVERLAP = ["serLines", "axId", "extLst"];

/**
 * The splices that stack the series of `plot`, a bar, area or line plot, as `stack` says; null: side by side. `sers`:
 * the ones that stay in it.
 */
export function stackSplices(
  t: XmlTokens,
  plot: number,
  stack: ChartStack | null,
  sers: readonly number[] = kidsOf(t, plot, "ser", CHART),
): XmlSplice[] {
  const name = tagName(t, plot);
  const local = localName(name);
  const p = name.slice(0, name.length - local.length);
  const bar = local === "barChart";
  const kids = childElements(t, plot);
  const named = (n: string): number | undefined => kids.find((k) => localName(tagName(t, k)) === n);
  const val = stack === null ? (bar ? "clustered" : "standard") : GROUPING[stack];
  const grouping = named("grouping");
  const dir = named("barDir");
  const first = t.start[plot + 1] ?? 0;
  const at = dir === undefined ? first : elementRange(t, dir).to;
  const out: XmlSplice[] = [
    grouping === undefined
      ? { from: at, to: at, text: `<${p}grouping val="${val}"/>` }
      : { ...elementRange(t, grouping), text: `<${p}grouping val="${val}"/>` },
  ];
  if (!bar) return out;
  const overlap = named("overlap");
  if (stack === null) {
    const was =
      overlap === undefined ? undefined : attributesOf(t, overlap).find((a) => a.name === "val");
    return was?.raw === "100" && overlap !== undefined
      ? [...out, { ...elementRange(t, overlap), text: "" }]
      : out;
  }
  out.push(...insideSplices(t, [plot, ...sers]));
  const text = `<${p}overlap val="100"/>`;
  if (overlap !== undefined) return [...out, { ...elementRange(t, overlap), text }];
  const next = kids.find((k) => AFTER_OVERLAP.includes(localName(tagName(t, k))));
  const end =
    next === undefined ? (t.start[t.pair[plot] ?? plot] ?? 0) : elementRange(t, next).from;
  return [...out, { from: end, to: end, text }];
}
