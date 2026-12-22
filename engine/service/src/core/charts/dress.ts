// What a person switches on and off on a chart that stands (ECMA-376 Part 1), written in its part: its title and its
// axes' titles, in the look they have or in the colour and face of the chart's other text; its gridlines, a new one's
// line as the other axis' is; where its value axes start and end; and the values at the points of some of its series.
import type { AxisEnds, AxisTitles, ChartDress, ChartGridlines } from "@agentic-office/types";
import { CHART } from "../sml/strict.ts";
import { kid } from "../sml/xml.ts";
import { childElements, elementRange, localName, tagName } from "../xml/access.ts";
import { spliceXml, type XmlSplice } from "../xml/patch.ts";
import { tokenizeXml, type XmlTokens } from "../xml/tokenize.ts";
import { axisTitleSplices, sideOf } from "./axis-title.ts";
import { secondValueAxis } from "./combine.ts";
import { firstAtSplices } from "./first-at.ts";
import { valueFormatsOf } from "./format.ts";
import type { ChartRead } from "./model.ts";
import { chartTitleXml } from "./new-text.ts";
import type { Paint } from "./paint.ts";
import { A, onFirst, readChart } from "./read.ts";
import { labelledSeries, seriesLabelSplices } from "./series-labels.ts";
import { chartTextSizes } from "./text-sizes.ts";
import { titleWords } from "./title-words.ts";

export interface DressIn extends ChartDress {
  /** Whether each series, in the read's order, has its values written at its points; undefined as it has them. */
  readonly labels?: readonly (boolean | undefined)[];
}

/** A chart's axis across, its value axis, and its second one at the right; each undefined where it has none. */
interface Axes {
  readonly category: number | undefined;
  readonly value: number | undefined;
  readonly second: number | undefined;
}
function axesOf(t: XmlTokens, read: ChartRead): Axes {
  return {
    category: read.axes.find((a) => a.kind === "category" || a.kind === "date")?.el,
    value: read.axes.find((a) => a.kind === "value")?.el,
    second: secondValueAxis(t, read)?.el,
  };
}

const GRID = ["majorGridlines", "minorGridlines"] as const;
const gridded = (t: XmlTokens, axis: number | undefined): boolean =>
  axis !== undefined && GRID.some((g) => kid(t, axis, g, CHART) !== undefined);

/** The axes a chart draws gridlines from; null for one with no axes. */
export function gridlinesOf(t: XmlTokens, read: ChartRead): ChartGridlines | null {
  const { category, value } = axesOf(t, read);
  if (category === undefined && value === undefined) return null;
  const [across, up] = [gridded(t, category), gridded(t, value)];
  return across ? (up ? "both" : "categories") : up ? "values" : "none";
}

const slice = (t: XmlTokens, el: number): string => {
  const r = elementRange(t, el);
  return t.source.slice(r.from, r.to);
};

function gridSplices(t: XmlTokens, axes: Axes, want: ChartGridlines, paint: Paint): XmlSplice[] {
  const like = [axes.value, axes.category].flatMap((x) => (x === undefined ? [] : (kid(t, x, "majorGridlines", CHART) ?? [])))[0];
  const line = `<c:majorGridlines xmlns:c="${CHART}" xmlns:a="${A}"><c:spPr><a:ln w="9525">${paint.rule}</a:ln></c:spPr></c:majorGridlines>`;
  const of = (axis: number | undefined, on: boolean): XmlSplice[] => {
    if (axis === undefined || on === gridded(t, axis)) return [];
    if (!on)
      return GRID.flatMap((g) => {
        const k = kid(t, axis, g, CHART);
        return k === undefined ? [] : [{ ...elementRange(t, k), text: "" }];
      });
    const pos = ["axPos", "delete", "scaling", "axId"].map((k) => kid(t, axis, k, CHART)).find((k) => k !== undefined);
    const at = pos === undefined ? (t.start[axis + 1] ?? 0) : elementRange(t, pos).to;
    return [{ from: at, to: at, text: like === undefined ? line : slice(t, like) }];
  };
  return [...of(axes.value, want === "values" || want === "both"), ...of(axes.category, want === "categories" || want === "both")];
}

/**
 * The splices that give a value axis these ends: its c:scaling's other children kept, in the schema's order (logBase,
 * orientation, max, min).
 */
export function endsSplices(t: XmlTokens, axis: number, ends: AxisEnds): XmlSplice[] {
  const scaling = kid(t, axis, "scaling", CHART);
  const c = tagName(t, axis).replace(/[^:]*$/u, "");
  const kept = (name: string): string => {
    const k = scaling === undefined ? undefined : kid(t, scaling, name, CHART);
    return k === undefined ? "" : slice(t, k);
  };
  const end = (name: string, v: number | null): string => (v === null ? "" : `<${c}${name} val="${v}"/>`);
  const orientation = kept("orientation") || `<${c}orientation val="minMax"/>`;
  const text = `<${c}scaling>${kept("logBase")}${orientation}${end("max", ends.max)}${end("min", ends.min)}${kept("extLst")}</${c}scaling>`;
  if (scaling !== undefined) return [{ ...elementRange(t, scaling), text }];
  const id = kid(t, axis, "axId", CHART);
  const at = id === undefined ? (t.start[axis + 1] ?? 0) : elementRange(t, id).to;
  return [{ from: at, to: at, text }];
}

/** The fill the chart's own texts are drawn in, its axes' first; null where none names one. */
function textFill(t: XmlTokens, read: ChartRead): string | null {
  const chart = kid(t, t.root, "chart", CHART);
  const legend = chart === undefined ? undefined : kid(t, chart, "legend", CHART);
  const holders = [...read.axes.filter((a) => !a.deleted).map((a) => a.el), ...(legend === undefined ? [] : [legend]), t.root];
  const down = (el: number | undefined, name: string): number | undefined => (el === undefined ? undefined : kid(t, el, name, A));
  for (const h of holders) {
    const fill = down(down(down(down(kid(t, h, "txPr", CHART), "p"), "pPr"), "defRPr"), "solidFill");
    if (fill !== undefined) return slice(t, fill);
  }
  return null;
}

/** The chart's title of `text`, or none; an automatic one goes with it. */
function chartTitleSplices(t: XmlTokens, text: string | null, paint: Paint, sz: number): XmlSplice[] {
  const chart = kid(t, t.root, "chart", CHART);
  if (chart === undefined) return [];
  const c = tagName(t, chart).replace(/[^:]*$/u, "");
  const [old, auto] = [kid(t, chart, "title", CHART), kid(t, chart, "autoTitleDeleted", CHART)];
  const first = t.start[chart + 1] ?? 0;
  const off = `<${c}autoTitleDeleted val="${text === null ? 1 : 0}"/>`;
  const after = old === undefined ? first : elementRange(t, old).to;
  const said = auto === undefined ? { from: after, to: after, text: off } : { ...elementRange(t, auto), text: off };
  const words = old === undefined || text === null ? null : titleWords(t, old, text);
  if (words !== null) return [...words, said];
  const xml = text === null ? "" : chartTitleXml(text, `${paint.text(65_000)}${paint.face}`, sz).replace("<c:title>", `<c:title xmlns:c="${CHART}" xmlns:a="${A}">`);
  return [{ ...(old === undefined ? { from: first, to: first } : elementRange(t, old)), text: xml }, said];
}

/** An axis drawn again where the chart hid it: one that is given a title, or whose values nothing else says any more. */
function drawnAgain(t: XmlTokens, read: ChartRead, axes: Axes, d: DressIn): XmlSplice[] {
  const now = labelledSeries(t, read);
  const bare = d.labels !== undefined && now.includes(true) && now.every((x, i) => !(d.labels?.[i] ?? x));
  const asked = [
    ...(typeof d.axisTitles?.category === "string" ? [axes.category] : []),
    ...(typeof d.axisTitles?.value === "string" || bare ? [axes.value] : []),
  ];
  return read.axes.flatMap((a) => {
    const off = a.deleted && asked.includes(a.el) ? kid(t, a.el, "delete", CHART) : undefined;
    return off === undefined ? [] : [{ ...elementRange(t, off), text: `<${tagName(t, off)} val="0"/>` }];
  });
}

/** A new title's size over other text at `sz`: a fifth larger, up to 18 points, and never smaller. */
const titleSize = (sz: number): number => Math.max(sz, Math.min(1800, Math.round(sz * 0.012) * 100));

/** Hundredths of a point of a text the chart has none of and no other text to go by. */
const PLAIN = 1000;

function titlesSplices(t: XmlTokens, axes: Axes, want: AxisTitles, as: { paint: Paint; size: (part: string) => number }): XmlSplice[] {
  return (["category", "value", "second"] as const).flatMap((k) => {
    const [el, text] = [axes[k], want[k]];
    if (el === undefined || text === undefined) return [];
    const part = k === "category" ? "category axis" : "value axis";
    return axisTitleSplices(t, el, text, { paint: as.paint, sz: as.size(part), side: sideOf(t, el) });
  });
}

/** A chart part's text dressed as `d` says; a part of it the chart has no axis for is left. */
export function dressed(xml: string, d: DressIn, { paint, themed }: { readonly paint: Paint; readonly themed: boolean }): string {
  const r = tokenizeXml(xml);
  if (!r.ok) return xml;
  const t = r.tokens;
  const read = readChart(t);
  if (read.ex) return xml;
  const axes = axesOf(t, read);
  const fill = textFill(t, read);
  const own = fill === null ? paint : { ...paint, text: () => fill };
  const sizes = chartTextSizes(t, read);
  const size = (part: string): number =>
    (sizes.find((s) => s.part === `${part} title`) ?? sizes.find((s) => s.part === part) ?? sizes.find((s) => s.part !== "title"))?.sz ?? PLAIN;
  const ends = ([[axes.value, d.ends], [axes.second, d.secondEnds]] as const).flatMap(([el, e]) =>
    el === undefined || e === undefined ? [] : endsSplices(t, el, e),
  );
  const first = onFirst(t, read);
  const f = valueFormatsOf(t, read);
  const apart = themed ? formedApart(read, first) : new Set<number>();
  return spliceXml(xml, [
    ...ends,
    ...drawnAgain(t, read, axes, d),
    ...(d.firstAt === undefined || axes.category === undefined ? [] : firstAtSplices(t, axes.category, axes.value, d.firstAt)),
    ...(d.gridlines === undefined ? [] : gridSplices(t, axes, d.gridlines, paint)),
    ...(d.axisTitles === undefined ? [] : titlesSplices(t, axes, d.axisTitles, { paint: own, size })),
    ...(d.title === undefined ? [] : chartTitleSplices(t, d.title, own, titleSize(size("category axis")))),
    ...(d.labels === undefined
      ? []
      : seriesLabelSplices(t, read, d.labels, (ser) => ({
          code: first.has(ser) && !apart.has(ser) ? (f.axis ?? f.labels) : null,
          inside: insideOf(t, read, ser),
          themed,
        }))),
  ]);
}

/** The series of the first axis with a format of their own beside others: money beside counts is labelled as money. */
function formedApart(read: ChartRead, first: ReadonlySet<number>): ReadonlySet<number> {
  const codes = read.series.flatMap((s) => (first.has(s.el) ? [{ el: s.el, code: s.values.formatCode ?? "General" }] : []));
  const mixed = new Set(codes.map((x) => x.code)).size > 1;
  return new Set(codes.flatMap((x) => (mixed && x.code !== "General" ? [x.el] : [])));
}

/** Whether a series' labels sit on its own colour: an area's, or a stacked bar's. */
function insideOf(t: XmlTokens, read: ChartRead, ser: number): boolean {
  const plot = read.plots.find((p) => childElements(t, p.el).includes(ser));
  return plot !== undefined && (localName(tagName(t, plot.el)).startsWith("area") || plot.stack !== null);
}
