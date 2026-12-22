// The words of a chart that stand on its ground: its title, its axes' names and titles, its legend and the labels beside
// its marks, each with the colour it draws in, its own else the chart's (ECMA-376 Part 1). A label drawn inside a bar or
// a slice, or on a fill of its own, stands on that and is none of them; one placed as the application finds best may.
import { fillIn, firstColor } from "../pml/color.ts";
import type { ColorValue } from "@agentic-office/contracts";
import type { ChartTextPart } from "@agentic-office/types";
import type { Fill } from "../pml/index.ts";
import { attr, bool, kid, kids } from "../sml/xml.ts";
import { spliceXml } from "../xml/patch.ts";
import { tokenizeXml, type XmlTokens } from "../xml/tokenize.ts";
import type { ChartRead } from "./model.ts";
import { A, CHART, readChart } from "./read.ts";
import { chartTextDefaults, defaults } from "./taken-look.ts";
import { chartTextSizes, inkSet, textSplices, type ChartTextSize } from "./text-sizes.ts";

export interface GroundText {
  readonly part: ChartTextPart;
  /** The element that holds it, one of its part's. */
  readonly el: number;
  /** Hundredths of a point, as the chart draws it. */
  readonly sz: number;
  readonly bold: boolean;
  /** Null where neither it nor the chart states one, so the text colour tx1. */
  readonly colour: ColorValue | null;
}

const BESIDE: ReadonlySet<string> = new Set(["outEnd", "t", "b", "l", "r"]);

/** Whether a c:dLbls stands beside its marks: where it says so, else by its plot, whose own way that is. */
function beside(t: XmlTokens, read: ChartRead, labels: number): boolean {
  const pos = kid(t, labels, "dLblPos", CHART);
  if (pos !== undefined) return BESIDE.has(attr(t, pos, "val") ?? "");
  const holds = (el: number): boolean => kid(t, el, "dLbls", CHART) === labels;
  const plot = read.plots.find((p) => holds(p.el)) ?? read.plots[read.series.find((s) => holds(s.el))?.plot ?? -1];
  return plot?.local === "lineChart" || plot?.local === "scatterChart" || (plot?.local === "barChart" && plot.stack === null);
}

/** The run properties an element's words draw with, nearest first: its first run's, its paragraph's, its, the chart's. */
function propsOf(t: XmlTokens, el: number): number[] {
  const tx = kid(t, el, "tx", CHART);
  const rich = tx === undefined ? undefined : kid(t, tx, "rich", CHART);
  const p = rich === undefined ? undefined : kids(t, rich, "p", A)[0];
  const run = p === undefined ? undefined : kids(t, p, "r", A)[0];
  const own = [run === undefined ? undefined : kid(t, run, "rPr", A), defaults(t, rich), defaults(t, kid(t, el, "txPr", CHART))];
  return [...own.filter((x) => x !== undefined), ...chartTextDefaults(t)];
}

/** Whether the plot has a fill of its own, on which the labels beside its marks stand. */
function plotFilled(t: XmlTokens): boolean {
  const chart = kid(t, t.root, "chart", CHART);
  const area = chart === undefined ? undefined : kid(t, chart, "plotArea", CHART);
  const fill = area === undefined ? "inherited" : fillIn(t, kid(t, area, "spPr", CHART));
  return fill !== "none" && fill !== "inherited";
}

/** The words of a chart, whose parts `sizes` lists, that stand on its ground. */
export function groundTexts(t: XmlTokens, read: ChartRead, sizes: readonly ChartTextSize[]): GroundText[] {
  const filled = plotFilled(t);
  return sizes.flatMap(({ part, sz, els }) =>
    els.flatMap((el): GroundText[] => {
      const sp = part.endsWith(" axis") ? undefined : kid(t, el, "spPr", CHART);
      const own = fillIn(t, sp);
      if ((own !== "none" && own !== "inherited") || (part === "data labels" && (filled || !beside(t, read, el)))) return [];
      const props = propsOf(t, el);
      const solid = props.map((p) => kid(t, p, "solidFill", A)).find((f) => f !== undefined);
      const b = props.map((p) => attr(t, p, "b")).find((v) => v !== undefined);
      return [{ part, el, sz, bold: bool(b, false), colour: solid === undefined ? null : firstColor(t, solid) }];
    }),
  );
}

/** The chart's ground: the fill of its own area. */
export const groundFill = (t: XmlTokens): Fill => fillIn(t, kid(t, t.root, "spPr", CHART));

/** The one plain colour of these words, a theme colour's name or six hex digits; "" for the text's own, or for others. */
export function oneInk(texts: readonly GroundText[]): string {
  const names = new Set(
    texts.map(({ colour: c }) => (c === null || !("mods" in c) || c.mods.length > 0 ? "" : "rgb" in c ? c.rgb : c.slot)),
  );
  const [only = ""] = names;
  return names.size !== 1 || /^(?:tx1|dk1|phClr)$/u.test(only) ? "" : only;
}

/** The words of a chart part's text that stand on its ground; none where it does not read. */
function groundIn(xml: string): { readonly t: XmlTokens; readonly texts: readonly GroundText[] } | null {
  const r = tokenizeXml(xml);
  if (!r.ok) return null;
  const read = readChart(r.tokens);
  return read.ex ? null : { t: r.tokens, texts: groundTexts(r.tokens, read, chartTextSizes(r.tokens, read)) };
}

/** A chart part's text with the words on its ground in `colour`, a theme colour's name or six hex digits. */
export function inked(xml: string, colour: string): string {
  const g = groundIn(xml);
  return g === null ? xml : spliceXml(xml, g.texts.flatMap(({ el }) => textSplices(g.t, el, inkSet(colour))));
}

/** What `to` makes of a chart part's text, with the words it puts on in the one colour the chart's have, where they have one. */
export function inInk(xml: string, to: (xml: string) => string): string {
  const was = oneInk(groundIn(xml)?.texts ?? []);
  return was === "" ? to(xml) : inked(to(xml), was);
}
