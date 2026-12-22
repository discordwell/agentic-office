// Each point's value written at it (ECMA-376 Part 1, c:dLbls with c:showVal): the element a new series takes, and the
// labels of a chart the file holds switched on or off in place, the rest of each c:dLbls kept, its look and its points'
// own words. Where Excel takes no such position the labels state none and sit where it puts them: outside the end of a
// bar stacked on another is one it refuses, and the file with it. A label that so sits on a bar's or an area's colour
// has the ground behind it, as its dark text is not read on every colour.
import { CHART } from "../sml/strict.ts";
import { attr, bool, descendants, kid } from "../sml/xml.ts";
import { childElements, elementRange, localName, tagName } from "../xml/access.ts";
import { escapeAttribute } from "../xml/escape.ts";
import type { XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { drawsValues, labelFormatSplice, valueLabels } from "./format.ts";
import { paintOf } from "./paint.ts";
import { A } from "./read.ts";

/** A series' children after its c:dLbls, in any chart type's order. */
export const AFTER_LABELS: readonly string[] = ["trendline", "errBars", "cat", "val", "xVal", "yVal", "shape", "smooth", "extLst"];
/** A c:dLbls's children after c:showVal. */
const AFTER_SHOW = ["showCatName", "showSerName", "showPercent", "showBubbleSize", "separator", "showLeaderLines", "leaderLines", "extLst"];

/** A c:dLbls in prefix `p` that writes values in `code`, null for their own; `look` its c:spPr, c:txPr and place. */
export function valueLabelsXml(p: string, code: string | null, look = ""): string {
  const fmt = code === null ? "" : `<${p}numFmt formatCode="${escapeAttribute(code, '"')}" sourceLinked="0"/>`;
  const show = ["LegendKey", "Val", "CatName", "SerName", "Percent", "BubbleSize"]
    .map((n) => `<${p}show${n} val="${n === "Val" ? 1 : 0}"/>`)
    .join("");
  return `<${p}dLbls>${fmt}${look}${show}</${p}dLbls>`;
}

/** The c:spPr of a label that sits on a colour: the ground's own behind it, no line; `bind` where nothing binds a:. */
export const onColour = (p: string, a: string, ground: string, bind = false): string =>
  `<${p}spPr${bind ? ` xmlns:${a.slice(0, -1)}="${A}"` : ""}>${ground}<${a}ln><${a}noFill/></${a}ln></${p}spPr>`;

const prefixAt = (t: XmlTokens, el: number): string => {
  const name = tagName(t, el);
  return name.slice(0, name.length - localName(name).length);
};

/** `text` in place of `el`'s child `local`, or before the first of `after`. */
function put(t: XmlTokens, el: number, local: string, text: string, after: readonly string[]): XmlSplice {
  const children = childElements(t, el);
  const old = children.find((k) => localName(tagName(t, k)) === local);
  if (old !== undefined) return { ...elementRange(t, old), text };
  const next = children.find((k) => after.includes(localName(tagName(t, k))));
  const at = next === undefined ? (t.start[t.pair[el] ?? el] ?? 0) : elementRange(t, next).from;
  return { from: at, to: at, text };
}

const showVal = (t: XmlTokens, el: number, on: boolean): XmlSplice =>
  put(t, el, "showVal", `<${prefixAt(t, el)}showVal val="${on ? 1 : 0}"/>`, AFTER_SHOW);

/** How new labels are written: their values' code, null for their own, and whether they sit on a colour, in which file. */
export interface LabelsAs {
  readonly code: string | null;
  readonly inside: boolean;
  readonly themed: boolean;
}
const groundOf = (p: string, themed: boolean): string => onColour(p, "a:", paintOf(themed, "a:").fill("bg1"), true);

/** The values of the series `sers` of `plot` written at their points, or no value written at any. */
export function valueLabelSplices(
  t: XmlTokens,
  plot: number,
  sers: readonly number[],
  on: boolean,
  { code, inside, themed }: LabelsAs,
): XmlSplice[] {
  if (!on) return valueLabels(t, [plot, ...sers]).map((l) => showVal(t, l, false));
  const fresh = (p: string): string => valueLabelsXml(p, code, inside ? groundOf(p, themed) : "");
  const all = kid(t, plot, "dLbls", CHART);
  const drawn = all !== undefined && drawsValues(t, all);
  return sers.flatMap((ser): XmlSplice[] => {
    const own = kid(t, ser, "dLbls", CHART);
    if (own === undefined && drawn) return [];
    const gone = own === undefined ? undefined : kid(t, own, "delete", CHART);
    if (own === undefined || (gone !== undefined && bool(attr(t, gone, "val"), true)))
      return [put(t, ser, "dLbls", fresh(prefixAt(t, ser)), AFTER_LABELS)];
    if (drawsValues(t, own)) return [];
    return [...(code === null ? [] : [labelFormatSplice(t, own, code)]), showVal(t, own, true)];
  });
}

/** The labels of `holders` (a plot and its series) whose bars are to be stacked, taken off a place outside their ends. */
export const insideSplices = (t: XmlTokens, holders: readonly number[]): XmlSplice[] =>
  holders
    .flatMap((h) => kid(t, h, "dLbls", CHART) ?? [])
    .flatMap((d) => descendants(t, d, "dLblPos", CHART))
    .filter((at) => attr(t, at, "val") === "outEnd")
    .map((at) => ({ ...elementRange(t, at), text: "" }));

/** The labels of `holders` that write values in the usual dark text given the ground behind them, for bars newly stacked. */
export const groundSplices = (t: XmlTokens, holders: readonly number[], themed: boolean): XmlSplice[] =>
  holders
    .flatMap((h) => kid(t, h, "dLbls", CHART) ?? [])
    .filter((d) => {
      const text = kid(t, d, "txPr", CHART);
      const inks = text === undefined ? [] : ["schemeClr", "srgbClr"].flatMap((n) => descendants(t, text, n, A));
      return drawsValues(t, d) && inks.every((k) => attr(t, k, "val") === "tx1");
    })
    .map((d) => put(t, d, "spPr", groundOf(prefixAt(t, d), themed), ["txPr", "dLblPos", "showLegendKey", "showVal", ...AFTER_SHOW]));
