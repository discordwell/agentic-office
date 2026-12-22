// The look a new chart takes from a chart the file holds (ECMA-376 Part 1): the text of its title, its axes' titles and
// labels, its data labels and legend; each axis's gridlines, tick marks and line; its legend's place, its series'
// colours, how close its bars stand, and its frame's corners and border. Each is what that chart states, null where it
// states nothing, and the new chart then states nothing either: what a chart leaves unsaid one reader draws otherwise
// than the next (a title that gives no weight is bold in one and plain in another), and only the same silence draws the
// two alike in each.
import { attr, bool, int, kid, kids } from "../sml/xml.ts";
import { childElements, elementRange, localName, tagName } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { accents, ownColour, type Palette } from "./colours.ts";
import type { ChartAxis, ChartRead, ChartSeries } from "./model.ts";
import { A, CHART } from "./read.ts";
import { idxOf, perPoint } from "./series-look.ts";

/** What a text states of its look; each null where it states none, so what the chart's own text gives it. */
export interface TextLook {
  /** Hundredths of a point. */
  readonly sz: number | null;
  readonly bold: boolean | null;
  readonly italic: boolean | null;
  /** Its colour element, in prefix a:. */
  readonly colour: string | null;
  /** Its a:latin typeface. */
  readonly face: string | null;
}
/** What a line states: a colour element in prefix a:, a width in EMU and a dash, each null where it states none. */
export interface LineLook {
  readonly colour: string | null;
  readonly w: number | null;
  readonly dash: string | null;
}

export interface AxisLook {
  /** c:majorTickMark and c:minorTickMark: none, in, out or cross; null where it states none. */
  readonly ticks: string | null;
  readonly minor: string | null;
  /** Its gridlines' line; null: none. */
  readonly gridlines: LineLook | null;
  /** Its line; null: none is drawn. */
  readonly line: LineLook | null;
  /** Its labels' text; null where it draws no labels. */
  readonly text: TextLook | null;
  /** Its title's text; null where it has none. */
  readonly title: TextLook | null;
}

export interface TakenLook {
  /** The chart's own text properties, which every text that states none of its own draws with. */
  readonly text: TextLook;
  /** null where it draws no title. */
  readonly title: TextLook | null;
  /** null where it draws no such axis, as a pie. */
  readonly category: AxisLook | null;
  readonly value: AxisLook | null;
  /** Its series draw their values as labels. */
  readonly labels: boolean;
  /** Its data labels' and its legend's text; where it draws none, its axis labels'. */
  readonly labelText: TextLook;
  readonly legend: TextLook;
  /** c:legendPos; null where it has no legend. */
  readonly legendAt: string | null;
  /** Its series' colours as it draws them, by place, a colour element in prefix a:; null where it is no one colour. */
  readonly series: readonly (string | null)[];
  /** A pie's slices', by place. */
  readonly slices: readonly (string | null)[];
  /** c:gapWidth and c:overlap of its bars, each null where it states none; null for a chart with no bars. */
  readonly bars: { readonly gap: number | null; readonly overlap: number | null } | null;
  readonly frame: FrameLook;
}

/** The chart area's frame. */
export interface FrameLook {
  /** c:roundedCorners; null where it states none, which Excel draws round (seen in its drawing of such a workbook). */
  readonly rounded: boolean | null;
  /** Its border, as an axis's line. */
  readonly line: LineLook | null;
}

const ours = (xml: string): string => xml.replace(/<(\/?)(?:[\w.-]+:)?/gu, "<$1a:");

/** The colour element of `holder`'s a:solidFill, in prefix a:; null where it has none. */
function colourOf(t: XmlTokens, holder: number): string | null {
  const fill = kid(t, holder, "solidFill", A);
  const clr = fill === undefined ? undefined : childElements(t, fill)[0];
  if (clr === undefined) return null;
  const r = elementRange(t, clr);
  return ours(t.source.slice(r.from, r.to));
}

/** A text body's first paragraph's default run properties. */
export function defaults(t: XmlTokens, body: number | undefined): number | undefined {
  const p = body === undefined ? undefined : kids(t, body, "p", A)[0];
  const ppr = p === undefined ? undefined : kid(t, p, "pPr", A);
  return ppr === undefined ? undefined : kid(t, ppr, "defRPr", A);
}

const held = (...els: readonly (number | undefined)[]): number[] => els.filter((x) => x !== undefined);

/** Where the chart states how every text with none of its own draws, and where a title does for all its words. */
export const chartTextDefaults = (t: XmlTokens): number[] => held(defaults(t, kid(t, t.root, "txPr", CHART)));
const richOf = (t: XmlTokens, title: number): number | undefined => {
  const tx = kid(t, title, "tx", CHART);
  return tx === undefined ? undefined : kid(t, tx, "rich", CHART);
};
export const titleTextDefaults = (t: XmlTokens, title: number): number[] =>
  held(defaults(t, richOf(t, title)), defaults(t, kid(t, title, "txPr", CHART)));

/** What the run properties `props` state together, the nearest first. */
function textOf(t: XmlTokens, props: readonly number[]): TextLook {
  const first = <T>(of: (p: number) => T | null | undefined): T | null => {
    for (const p of props) {
      const v = of(p);
      if (v !== null && v !== undefined) return v;
    }
    return null;
  };
  const flag = (name: string): boolean | null => first((p) => { const v = attr(t, p, name); return v === undefined ? null : bool(v, false); });
  return {
    sz: first((p) => int(attr(t, p, "sz"))),
    bold: flag("b"),
    italic: flag("i"),
    colour: first((p) => colourOf(t, p)),
    face: first((p) => { const l = kid(t, p, "latin", A); return l === undefined ? null : attr(t, l, "typeface"); }),
  };
}

/** What a title states: its first run, then its paragraph, then its own text properties. */
function titleLook(t: XmlTokens, holder: number | undefined): TextLook | null {
  const title = holder === undefined ? undefined : kid(t, holder, "title", CHART);
  if (title === undefined) return null;
  const rich = richOf(t, title);
  const p = rich === undefined ? undefined : kids(t, rich, "p", A)[0];
  const run = p === undefined ? undefined : kids(t, p, "r", A)[0];
  const own = run === undefined ? undefined : kid(t, run, "rPr", A);
  return textOf(t, [...held(own), ...titleTextDefaults(t, title)]);
}

const textIn = (t: XmlTokens, el: number): TextLook => textOf(t, held(defaults(t, kid(t, el, "txPr", CHART))));

/** The line of `holder`'s c:spPr; null for one it does not draw. */
function lineOf(t: XmlTokens, holder: number): LineLook | null {
  const sp = kid(t, holder, "spPr", CHART);
  const ln = sp === undefined ? undefined : kid(t, sp, "ln", A);
  if (ln === undefined) return { colour: null, w: null, dash: null };
  if (kid(t, ln, "noFill", A) !== undefined) return null;
  const dash = kid(t, ln, "prstDash", A);
  return { colour: colourOf(t, ln), w: int(attr(t, ln, "w")), dash: dash === undefined ? null : (attr(t, dash, "val") ?? null) };
}

function axisLook(t: XmlTokens, a: ChartAxis | undefined): AxisLook | null {
  if (a === undefined || a.deleted) return null;
  const val = (name: string): string | null => {
    const el = kid(t, a.el, name, CHART);
    return el === undefined ? null : (attr(t, el, "val") ?? "cross");
  };
  const grid = kid(t, a.el, "majorGridlines", CHART);
  return {
    ticks: val("majorTickMark"),
    minor: val("minorTickMark"),
    gridlines: grid === undefined ? null : lineOf(t, grid),
    line: lineOf(t, a.el),
    text: val("tickLblPos") === "none" ? null : textIn(t, a.el),
    title: titleLook(t, a.el),
  };
}

/** The axis its categories, or a scatter's x values, stand on, and the one its values are read from. */
function axesOf(t: XmlTokens, read: ChartRead): { readonly across: ChartAxis | undefined; readonly up: ChartAxis | undefined } {
  const across = read.axes.find((a) => a.kind === "category" || a.kind === "date");
  const values = read.axes.filter((a) => a.kind === "value");
  if (across !== undefined) return { across, up: values[0] };
  const flat = (a: ChartAxis): boolean => {
    const pos = kid(t, a.el, "axPos", CHART);
    return ["b", "t"].includes((pos === undefined ? undefined : attr(t, pos, "val")) ?? "");
  };
  return { across: values.find(flat), up: values.find((a) => !flat(a)) };
}

const localOf = (t: XmlTokens, el: number): string => localName(tagName(t, el));

/** A series' colour as the chart draws it; a scatter's is its markers'. */
function drawnColour(t: XmlTokens, read: ChartRead, s: ChartSeries, at: number, palette: Palette): string | null {
  const plot = read.plots[s.plot];
  // One colour a point, or a point picked out in another, tells no colour of the series.
  if (plot === undefined || perPoint(t, plot.el, read.series.length) || kid(t, s.el, "dPt", CHART) !== undefined) return null;
  const marker = plot.local === "scatterChart" ? kid(t, s.el, "marker", CHART) : undefined;
  const sp = marker === undefined ? undefined : kid(t, marker, "spPr", CHART);
  const own = sp === undefined ? null : colourOf(t, sp);
  if (plot.local === "scatterChart") return own;
  const xml = (ownColour(t, s.el) ?? palette?.(idxOf(t, s.el, at)))?.xml;
  return xml == null ? null : ours(xml);
}

/** A pie's slices' colours, by place, as far as they are stated. */
function slicesOf(t: XmlTokens, read: ChartRead): (string | null)[] {
  const s = read.series[0];
  if (s === undefined || read.plots[s.plot]?.words.includes("pie") !== true) return [];
  const out: (string | null)[] = [];
  for (const d of kids(t, s.el, "dPt", CHART)) {
    const [idx, sp] = [kid(t, d, "idx", CHART), kid(t, d, "spPr", CHART)];
    const k = idx === undefined ? null : int(attr(t, idx, "val"));
    if (k === null || k > 100) continue;
    while (out.length <= k) out.push(null);
    out[k] = sp === undefined ? null : colourOf(t, sp);
  }
  return out;
}

function barsOf(t: XmlTokens, read: ChartRead): TakenLook["bars"] {
  const plot = read.plots.find((p) => p.local === "barChart");
  if (plot === undefined) return null;
  const val = (name: string): number | null => {
    const el = kid(t, plot.el, name, CHART);
    return el === undefined ? null : int(attr(t, el, "val"));
  };
  return { gap: val("gapWidth"), overlap: plot.stack === null ? val("overlap") : null };
}

/** The text of the first of `els` that states any; null where none does. */
const statedIn = (t: XmlTokens, els: readonly (number | undefined)[]): TextLook | null =>
  held(...els).map((el) => textIn(t, el)).find((x) => Object.values(x).some((v) => v !== null)) ?? null;

/** The look of the chart read as `read`; `palette`: the colours its series draw with by themselves. */
export function takenLook(t: XmlTokens, read: ChartRead, palette: Palette = accents("a:")): TakenLook {
  const chart = kid(t, t.root, "chart", CHART);
  const { across, up } = axesOf(t, read);
  const [category, value] = [axisLook(t, across), axisLook(t, up)];
  const text = textOf(t, chartTextDefaults(t));
  const legend = chart === undefined ? undefined : kid(t, chart, "legend", CHART);
  const nothing: TextLook = { sz: null, bold: null, italic: null, colour: null, face: null };
  const other = text.sz === null ? (category?.text ?? value?.text ?? nothing) : nothing;
  const labelled = read.series.filter((s) => s.showsValues);
  const rounded = kid(t, t.root, "roundedCorners", CHART);
  return {
    text,
    title: titleLook(t, chart),
    category,
    value,
    labels: labelled.length > 0,
    labelText: labelled.length === 0 ? other : (statedIn(t, [...labelled, ...read.plots].map((x) => kid(t, x.el, "dLbls", CHART))) ?? nothing),
    legend: legend === undefined ? other : textIn(t, legend),
    legendAt: read.legend,
    series: read.series.map((s, i) => drawnColour(t, read, s, i, palette)),
    slices: slicesOf(t, read),
    bars: barsOf(t, read),
    frame: { rounded: rounded === undefined ? null : bool(attr(t, rounded, "val"), true), line: lineOf(t, t.root) },
  };
}
