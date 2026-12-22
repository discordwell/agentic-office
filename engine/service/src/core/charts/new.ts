// A new chart part (ECMA-376 Part 1), the one writer for a slide's chart and a worksheet's: a bar, column, line, area
// or pie chart of categories and series, its bars or areas stacked where asked, or a scatter of x and y values, read
// from the cells its references name, whose values the caches repeat so every reader draws them at once. Every fill,
// line and text names its colour. A file with a theme gets the theme's accents and body face; a file with none gets
// the Office theme's own values, because a viewer resolves a theme colour through the file's theme part, and
// LibreOffice draws nothing for a colour it cannot resolve: a workbook with no theme drew a chart's bars, axes and
// gridlines empty.
import { columnLetters, type ChartKind, type ChartStack } from "@agentic-office/types";
import { XML_DECLARATION } from "../opc/edits.ts";
import { escapeAttribute, escapeText } from "../xml/escape.ts";
import { facesXml, OFFICE_GROUND, paintOf, type Faces, type OnDark, type Paint } from "./paint.ts";
import { shadesFor, type Ground, type Shade } from "./shades.ts";
import { A, CHART } from "./read.ts";
import { GROUPING } from "./stack.ts";
import { onColour, valueLabelsXml } from "./value-labels.ts";
import type { AxisLook, TakenLook, TextLook } from "./taken-look.ts";

const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

export type NewKind = ChartKind;
export interface NewPoints<T> {
  /** The formula text: "Summary!$C$4:$C$9". */
  readonly ref: string;
  readonly points: readonly T[];
  /** The cells' number format, which an axis linked to its source shows; absent is General. */
  readonly formatCode?: string;
  /** As categories, times or days with hours: each is a point of its own, never one of a day (time-axis.ts). */
  readonly hours?: boolean;
}
export interface NewSeries {
  /** The cell that names it with its text, or a typed name (ref null); null for none. */
  readonly name: { readonly ref: string | null; readonly text: string } | null;
  readonly values: NewPoints<number | null>;
  /** The code its labels draw in, where that is not the chart's numberFormat. */
  readonly labelCode?: string;
}
/** What the series are drawn against: category texts, or a scatter's x values. */
export type NewCategories = NewPoints<string> | NewPoints<number | null>;
export interface NewChart {
  readonly kind: NewKind;
  readonly title: string | null;
  /** A scatter's are its x values, numbers; a point that is not a number is left empty. */
  readonly categories: NewCategories | null;
  readonly series: readonly NewSeries[];
  /** The frame's height in EMU, which sizes its text. */
  readonly height: number;
  /** A slide's chart's width in EMU: one read across a room, whose text is larger. Absent: a worksheet's. */
  readonly width?: number;
  /** A slide's chart: its embedded workbook's relationship id, drawn with no backdrop. null: a worksheet's, on white. */
  readonly book: string | null;
  /** The file has a theme part, so colours and faces name the theme's. */
  readonly themed: boolean;
  /** The faces its words name; absent: the theme's body face. */
  readonly faces?: Faces;
  /** Axis titles, each null for none. */
  readonly axes?: { readonly categories: string | null; readonly values: string | null };
  /** The value axis's format code; absent or null shows the values' own. */
  readonly numberFormat?: string | null;
  /** A bar or column chart's categories in the accent colour, the rest grey. */
  readonly marked?: readonly number[];
  /** Each point labelled with its value, in numberFormat or the values' own. */
  readonly labels?: boolean;
  /**
   * The labels carry the values alone: no value axis and no gridlines, and the labels bold in the text colour, as a
   * slide's chart of a few bars reads finished.
   */
  readonly onLabels?: boolean;
  /** The legend's c:legendPos; null: none; absent: one for more than one series or a pie. */
  readonly legendAt?: string | null;
  /** The category labels' c:tickLblPos; absent: low when a value is below zero, else next to the axis. */
  readonly tickLabels?: string;
  /**
   * The look a chart the file holds gives it: its title's text, the axes' gridlines, tick marks, lines and label text,
   * and the data labels' and legend's text.
   */
  readonly like?: TakenLook;
  /** A bar, column or area chart's series one on another; absent or null: side by side. */
  readonly stack?: ChartStack | null;
  /** A bar chart's end for its first category; absent: the top. */
  readonly firstAt?: "top" | "bottom";
  /** The colours the file's theme gives, and the one under the chart; absent: the Office theme's on white. */
  readonly ground?: Ground;
  /** On a dark slide, how its texts, rules and series show there; absent: as on a light one. */
  readonly dark?: OnDark;
}
type Answer = Pick<NewChart, "marked" | "labels" | "numberFormat" | "stack"> & {
  /** The labels' size in hundredths of a point when they carry the values alone; absent: the chart's text. */
  readonly labelSz?: number;
  /** The labels' text as a chart the file holds draws its own; absent: the chart's text. */
  readonly labelLook?: TextLook;
};

export const NEW_SHEET = "Sheet1";
const x = (s: string): string => escapeText(s);
const attr = (s: string): string => escapeAttribute(s, '"');

/** The block a slide's chart reads in its own workbook: categories, and each series' name and values. */
export function newRefs(n: number, k: number): { cats: string; names: string[]; values: string[] } {
  const last = n + 1;
  return {
    cats: `${NEW_SHEET}!$A$2:$A$${last}`,
    names: Array.from({ length: k }, (_, i) => `${NEW_SHEET}!$${columnLetters(i + 2)}$1`),
    values: Array.from(
      { length: k },
      (_, i) => `${NEW_SHEET}!$${columnLetters(i + 2)}$2:$${columnLetters(i + 2)}$${last}`,
    ),
  };
}

const pts = (p: string, values: readonly (string | number | null)[]): string =>
  `<${p}ptCount val="${values.length}"/>${values
    .map((v, i) => (v === null ? "" : `<${p}pt idx="${i}"><${p}v>${x(String(v))}</${p}v></${p}pt>`))
    .join("")}`;

/** A text look's fill in prefix `a`: its own colour, else the text colour tx1. */
const inkOf = (paint: Paint, look: TextLook, a = "a:"): string =>
  look.colour === null
    ? paint.fill("tx1")
    : `<${a}solidFill>${look.colour.replace(/<(\/?)a:/gu, `<$1${a}`)}</${a}solidFill>`;

/** Text in the body face, at `sz` hundredths of a point in a 65% grey, or at the size and colour `look` gives. */
const txPr = (paint: Paint, sz: number, look: TextLook | null = null): string =>
  `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${look?.sz ?? sz}" b="0">${look === null ? paint.text(65_000) : inkOf(paint, look)}${paint.face}</a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>`;

/** A series' name, categories and values, each with its reference and its cache, in prefix `p`. */
export const nameXml = (p: string, n: NewSeries["name"]): string =>
  n === null
    ? ""
    : n.ref === null
      ? `<${p}tx><${p}v>${x(n.text)}</${p}v></${p}tx>`
      : `<${p}tx><${p}strRef><${p}f>${x(n.ref)}</${p}f><${p}strCache>${pts(p, [n.text])}</${p}strCache></${p}strRef></${p}tx>`;

export const catXml = (p: string, c: NewCategories | null): string =>
  c === null
    ? ""
    : `<${p}cat><${p}strRef><${p}f>${x(c.ref)}</${p}f><${p}strCache>${pts(p, c.points)}</${p}strCache></${p}strRef></${p}cat>`;
const numRefXml = (p: string, tag: string, v: NewPoints<number | null>): string =>
  `<${p}${tag}><${p}numRef><${p}f>${x(v.ref)}</${p}f><${p}numCache><${p}formatCode>${x(v.formatCode ?? "General")}</${p}formatCode>${pts(p, v.points)}</${p}numCache></${p}numRef></${p}${tag}>`;
export const valXml = (p: string, v: NewPoints<number | null>): string => numRefXml(p, "val", v);
/** A scatter's x values: a number reference with its cache, a point that is not a number left empty. */
export function xValXml(p: string, c: NewCategories | null): string {
  if (c === null) return "";
  const points: readonly (string | number | null)[] = c.points;
  return numRefXml(p, "xVal", {
    ...c,
    points: points.map((n) => (typeof n === "number" ? n : null)),
  });
}
export const yValXml = (p: string, v: NewPoints<number | null>): string => numRefXml(p, "yVal", v);

/** A series' look: a line for a line chart, markers alone for a scatter, a white-edged slice per point for a pie, a
 * fill for the rest. */
function lookXml(
  kind: NewKind,
  i: number,
  points: number,
  paint: Paint,
  p: string,
  a: string,
): string {
  if (kind === "line")
    return `<${p}spPr><${a}ln w="28575" cap="rnd">${paint.series(i)}<${a}round/></${a}ln></${p}spPr><${p}marker><${p}symbol val="none"/></${p}marker>`;
  if (kind === "scatter")
    return `<${p}spPr><${a}ln w="19050" cap="rnd"><${a}noFill/><${a}round/></${a}ln></${p}spPr><${p}marker><${p}symbol val="circle"/><${p}size val="5"/><${p}spPr>${paint.series(i)}<${a}ln w="9525">${paint.series(i)}</${a}ln></${p}spPr></${p}marker>`;
  if (kind === "pie") {
    const edge = `<${a}ln w="19050">${paint.fill("lt1")}</${a}ln>`;
    const slices = Array.from(
      { length: points },
      (_, k) =>
        `<${p}dPt><${p}idx val="${k}"/><${p}bubble3D val="0"/><${p}spPr>${paint.series(k)}${edge}</${p}spPr></${p}dPt>`,
    ).join("");
    return `<${p}spPr>${edge}</${p}spPr>${slices}`;
  }
  // A negative series place is a series whose answer is marked: grey, its marked points in the accent.
  const fill = `<${p}spPr>${i < 0 ? paint.grey(25_000) : paint.series(i)}</${p}spPr>`;
  return kind === "area" ? fill : `${fill}<${p}invertIfNegative val="0"/>`;
}

/** Where a value label sits. Excel takes outEnd on bars and pies only, and on a line or a scatter l, r, t, b or ctr;
 * an area, and a bar stacked on another, take none of these (inferred from Excel's label options for each type). */
const LABEL_AT: Readonly<Record<NewKind, string | null>> = {
  bar: "outEnd",
  column: "outEnd",
  pie: "outEnd",
  line: "t",
  scatter: "t",
  area: null,
};

/** The answer a bar series shows: its marked points in the accent colour over grey, and its values as labels. */
function answerXml(
  kind: NewKind,
  c: Answer,
  i: number,
  paint: Paint,
  p: string,
  a: string,
): string {
  const points = (c.marked ?? [])
    .map(
      (k) =>
        `<${p}dPt><${p}idx val="${k}"/><${p}invertIfNegative val="0"/><${p}bubble3D val="0"/><${p}spPr>${paint.series(i)}</${p}spPr></${p}dPt>`,
    )
    .join("");
  if (c.labels !== true) return points;
  const run = (sz: number, b: string, ink: string): string =>
    `<${p}txPr><${a}bodyPr/><${a}lstStyle/><${a}p><${a}pPr><${a}defRPr sz="${sz}" b="${b}">${ink}${paint.face}</${a}defRPr></${a}pPr><${a}endParaRPr lang="en-US"/></${a}p></${p}txPr>`;
  const text =
    c.labelSz !== undefined
      ? run(c.labelSz, "1", paint.text(85_000))
      : c.labelLook === undefined
        ? ""
        : run(c.labelLook.sz, "0", inkOf(paint, c.labelLook, a));
  const at = (c.stack ?? null) === null ? LABEL_AT[kind] : null;
  const pos = at === null ? "" : `<${p}dLblPos val="${at}"/>`;
  // On a dark slide the text is light, and is read on the colour as it is.
  const inside = kind === "area" || (kind !== "line" && (c.stack ?? null) !== null);
  const ground = onColour(p, a, inside && paint.light ? paint.fill("bg1") : `<${a}noFill/>`);
  return `${points}${valueLabelsXml(p, c.numberFormat ?? null, `${ground}${text}${pos}`)}`;
}

/**
 * Series `i` of a chart of `kind` in prefix `p`, its look in `paint`; `a` is the prefix the part binds to DrawingML,
 * or null when it binds none and the look declares its own. `answer`: a new sheet chart's marked points and labels.
 */
export function seriesXml(
  kind: NewKind,
  /** Its c:idx, which its colour goes by, and its place among the series. */
  at: { readonly idx: number; readonly order: number },
  s: NewSeries,
  categories: NewCategories | null,
  paint: {
    readonly themed: boolean;
    readonly p: string;
    readonly a: string | null;
    readonly dark?: OnDark | undefined;
    readonly faces?: Faces | undefined;
    /** Each series' colour by its c:idx; absent: the one at that place in their order (shades.ts). */
    readonly shades?: readonly (Shade | undefined)[];
  },
  answer: Answer = {},
): string {
  const { p } = paint;
  const i = at.idx;
  const a = paint.a ?? "a:";
  const marked = (answer.marked ?? []).length > 0;
  const drawn = paintOf(paint.themed, a, paint.dark, paint.faces, paint.shades);
  const points = categories?.points.length ?? s.values.points.length;
  const look = lookXml(kind, marked ? -1 : i, points, drawn, p, a);
  return [
    `<${p}ser${paint.a === null ? ` xmlns:a="${A}"` : ""}><${p}idx val="${i}"/><${p}order val="${at.order}"/>`,
    nameXml(p, s.name),
    look,
    answerXml(kind, s.labelCode === undefined ? answer : { ...answer, numberFormat: s.labelCode }, i, drawn, p, a),
    kind === "scatter"
      ? `${xValXml(p, categories)}${yValXml(p, s.values)}`
      : `${catXml(p, categories)}${valXml(p, s.values)}`,
    kind === "line" || kind === "scatter" ? `<${p}smooth val="0"/>` : "",
    `</${p}ser>`,
  ].join("");
}

function plotXml(c: NewChart, sers: string): string {
  const axes = `<c:axId val="500000001"/><c:axId val="500000002"/>`;
  const stack = c.stack ?? null;
  const group = (side: string): string =>
    `<c:grouping val="${stack === null ? side : GROUPING[stack]}"/>`;
  switch (c.kind) {
    case "bar":
    case "column":
      return `<c:barChart><c:barDir val="${c.kind === "bar" ? "bar" : "col"}"/>${group("clustered")}<c:varyColors val="0"/>${sers}<c:gapWidth val="80"/><c:overlap val="${stack === null ? -10 : 100}"/>${axes}</c:barChart>`;
    case "line":
      return `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${sers}<c:marker val="1"/>${axes}</c:lineChart>`;
    case "area":
      return `<c:areaChart>${group("standard")}<c:varyColors val="0"/>${sers}${axes}</c:areaChart>`;
    case "pie":
      return `<c:pieChart><c:varyColors val="1"/>${sers}<c:firstSliceAng val="0"/></c:pieChart>`;
    case "scatter":
      return `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${sers}${axes}</c:scatterChart>`;
  }
}

/** An axis's title, turned to read upward on an axis at the left. */
export function axisTitleXml(text: string, paint: Paint, sz: number, left: boolean): string {
  const body = left ? `<a:bodyPr rot="-5400000" vert="horz"/>` : `<a:bodyPr/>`;
  return `<c:title><c:tx><c:rich>${body}<a:lstStyle/><a:p><a:pPr><a:defRPr sz="${sz}" b="0">${paint.text(65_000)}${paint.face}</a:defRPr></a:pPr><a:r><a:rPr lang="en-US" sz="${sz}" b="0"/><a:t>${x(text)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`;
}

/**
 * The value axis's number format: the code named, else a 100% stack's shares in percent, else the values' own, linked
 * to its source.
 */
const valueFormat = (c: NewChart): string =>
  c.numberFormat == null
    ? c.stack === "percent"
      ? `<c:numFmt formatCode="0%" sourceLinked="0"/>`
      : `<c:numFmt formatCode="${attr(c.series[0]?.values.formatCode ?? "General")}" sourceLinked="1"/>`
    : `<c:numFmt formatCode="${attr(c.numberFormat)}" sourceLinked="0"/>`;

/** Where the labels of the axis across sit: as asked, else low when a value is below zero, clear of the bars. */
const labelsAt = (c: NewChart): string =>
  c.tickLabels ??
  (c.series.some((s) => s.values.points.some((v) => v !== null && v < 0)) ? "low" : "nextTo");

/** A scatter's two value axes: x along the bottom in its cells' format, y up the left with gridlines. */
function scatterAxesXml(c: NewChart, paint: Paint, sz: number): string {
  const line = `<c:spPr><a:ln w="9525">${paint.rule}</a:ln></c:spPr>`;
  const title = (text: string | null | undefined, left: boolean): string =>
    text == null ? "" : axisTitleXml(text, paint, sz, left);
  const scaled = (id: number, pos: string): string =>
    `<c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${pos}"/>`;
  const crossing = (cross: number): string =>
    `${txPr(paint, sz)}<c:crossAx val="${cross}"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/>`;
  const xFormat = `<c:numFmt formatCode="${attr(c.categories?.formatCode ?? "General")}" sourceLinked="1"/>`;
  return (
    `<c:valAx>${scaled(500_000_001, "b")}${title(c.axes?.categories, false)}${xFormat}<c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="${labelsAt(c)}"/>${line}${crossing(500_000_002)}</c:valAx>` +
    `<c:valAx>${scaled(500_000_002, "l")}<c:majorGridlines>${line}</c:majorGridlines>${title(c.axes?.values, true)}${valueFormat(c)}<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:spPr><a:ln><a:noFill/></a:ln></c:spPr>${crossing(500_000_001)}</c:valAx>`
  );
}

const NO_LINE = `<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>`;

/** An axis line as a chart the file holds draws it: none, its own, or the application's where it states nothing. */
function lineXml(l: AxisLook["line"]): string {
  if (l === null) return NO_LINE;
  if (l.colour === null && l.w === null) return "";
  const w = l.w === null ? "" : ` w="${l.w}"`;
  return `<c:spPr><a:ln${w}>${l.colour === null ? "" : `<a:solidFill>${l.colour}</a:solidFill>`}</a:ln></c:spPr>`;
}

/**
 * The axes. A chart with a value below zero puts its category labels at the low end, clear of the bars. Gridlines,
 * tick marks, axis lines and label text are a chart's the file holds (`like`), else gridlines across the values, no
 * tick marks and grey labels.
 */
function axesXml(c: NewChart, paint: Paint, sz: number): string {
  if (c.kind === "pie") return "";
  if (c.kind === "scatter") return scatterAxesXml(c, paint, sz);
  const [cat, val] = c.kind === "bar" ? ["l", "b"] : ["b", "l"];
  const line = `<c:spPr><a:ln w="9525">${paint.rule}</a:ln></c:spPr>`;
  // A bar chart draws its first category at the top unless asked for the bottom: its category axis runs down, and the
  // value axis crosses it at its maximum, so the values stay at the bottom.
  const down = c.kind === "bar" && c.firstAt !== "bottom";
  const common = `<c:scaling><c:orientation val="${down ? "maxMin" : "minMax"}"/></c:scaling><c:delete val="0"/>`;
  const title = (text: string | null | undefined, pos: string): string =>
    text == null ? "" : axisTitleXml(text, paint, sz, pos === "l");
  const bare = c.onLabels === true;
  const gridlines = `<c:majorGridlines>${line}</c:majorGridlines>`;
  const [across, up] = [c.like?.category, c.like?.value];
  const catGrid = across?.gridlines === true ? gridlines : "";
  const valGrid = bare || up?.gridlines === false ? "" : gridlines;
  const catLine = across == null ? line : lineXml(across.line);
  const valLine = up == null ? NO_LINE : lineXml(up.line);
  const ticks = (look: AxisLook | null | undefined): string =>
    `<c:majorTickMark val="${look?.ticks ?? "none"}"/><c:minorTickMark val="${look?.minor ?? "none"}"/>`;
  const labels = (look: AxisLook | null | undefined): string => txPr(paint, sz, look?.text ?? null);
  return (
    `<c:catAx><c:axId val="500000001"/>${common}<c:axPos val="${cat}"/>${catGrid}${title(c.axes?.categories, cat)}<c:numFmt formatCode="${attr(c.categories?.formatCode ?? "General")}" sourceLinked="1"/>${ticks(across)}<c:tickLblPos val="${labelsAt(c)}"/>${catLine}${labels(across)}<c:crossAx val="500000002"/><c:crosses val="autoZero"/><c:auto val="${c.categories?.hours === true ? 0 : 1}"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>` +
    `<c:valAx><c:axId val="500000002"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="${bare ? 1 : 0}"/><c:axPos val="${val}"/>${valGrid}${title(c.axes?.values, val)}${valueFormat(c)}${ticks(up)}<c:tickLblPos val="nextTo"/>${valLine}${labels(up)}<c:crossAx val="500000001"/><c:crosses val="${down ? "max" : "autoZero"}"/><c:crossBetween val="between"/></c:valAx>`
  );
}

/** A chart this wide on a slide is the slide's content; a narrower one stands beside other words. */
const WHOLE_SLIDE = 8 * 914_400;

/** Text sizes for a frame: smaller in a short frame, so labels fit, and larger across a slide. */
function sizes(height: number, width = 0): { readonly text: number; readonly title: number } {
  const inches = height / 914_400;
  if (width >= WHOLE_SLIDE && inches >= 2.75)
    return inches < 4 ? { text: 1400, title: 1600 } : { text: 1600, title: 1800 };
  return inches < 3
    ? { text: 1000, title: 1200 }
    : inches < 4.5
      ? { text: 1200, title: 1400 }
      : { text: 1400, title: 1600 };
}

/** A chart's title in the fill and face `look` gives, at `sz` hundredths of a point; `b`: bold, 1 or 0. */
export const chartTitleXml = (text: string, look: string, sz: number, b = "0"): string =>
  `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${sz}" b="${b}">${look}</a:defRPr></a:pPr><a:r><a:rPr lang="en-US" sz="${sz}" b="${b}"/><a:t>${x(text)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`;

/** The title: in the look of a chart's the file holds (`like`), else at `sz`, not bold, in a 65% grey. */
function titleXml(c: NewChart, paint: Paint, sz: number): string {
  if (c.title === null) return "";
  const like = c.like?.title ?? null;
  const typeface = like?.face ?? c.faces?.face ?? (c.themed ? "+mn-lt" : undefined);
  const face = facesXml(false, "a:", { ...c.faces, face: typeface });
  const size = like?.sz ?? sz;
  const b = like?.bold === true ? "1" : "0";
  const fill = like === null ? paint.text(65_000) : inkOf(paint, like);
  return chartTitleXml(c.title, `${fill}${face}`, size, b);
}

/**
 * The chart area's border: a chart the file holds gives its own, or none; else a worksheet's chart takes a light grey
 * line and a slide's none.
 */
function frameLine(c: NewChart, paint: Paint): string {
  const l = c.like?.frame.line;
  if (l === null) return `<a:ln><a:noFill/></a:ln>`;
  if (l === undefined || (l.colour === null && l.w === null))
    return c.book === null
      ? `<a:ln w="9525">${paint.rule}</a:ln>`
      : `<a:ln><a:noFill/></a:ln>`;
  const w = l.w === null ? "" : ` w="${l.w}"`;
  return `<a:ln${w}>${l.colour === null ? "" : `<a:solidFill>${l.colour}</a:solidFill>`}</a:ln>`;
}

/** The chart part's text. */
export function newChartXml(c: NewChart): string {
  const paint = paintOf(c.themed, "a:", c.dark, c.faces);
  const sz = sizes(c.height, c.width);
  const taken = c.like?.labelText ?? null;
  const answer: Answer =
    c.onLabels === true
      ? { ...c, labelSz: sz.text }
      : taken === null
        ? c
        : { ...c, labelLook: taken };
  const lighter = c.dark === undefined ? {} : { lighter: c.dark.lighter };
  const slices = c.kind === "pie" ? Math.max(...c.series.map((s) => s.values.points.length), 0) : 0;
  const shades = shadesFor(Math.max(c.series.length, slices), { ...(c.ground ?? OFFICE_GROUND), ...lighter });
  const sers = c.series
    .map((s, i) =>
      seriesXml(
        c.kind,
        { idx: i, order: i },
        s,
        c.categories,
        { themed: c.themed, p: "c:", a: "a:", dark: c.dark, faces: c.faces, shades },
        answer,
      ),
    )
    .join("");
  const at =
    c.legendAt !== undefined
      ? c.legendAt
      : c.series.length > 1 || c.kind === "pie"
        ? c.kind === "pie"
          ? "r"
          : "b"
        : null;
  const legend =
    at === null
      ? ""
      : `<c:legend><c:legendPos val="${attr(at)}"/><c:overlay val="0"/>${txPr(paint, sz.text, c.like?.legend ?? null)}</c:legend>`;
  const backdrop = `<c:spPr>${c.book === null ? paint.fill("bg1") : "<a:noFill/>"}${frameLine(c, paint)}</c:spPr>`;
  return [
    XML_DECLARATION,
    `<c:chartSpace xmlns:c="${CHART}" xmlns:a="${A}" xmlns:r="${R}">`,
    `<c:date1904 val="0"/><c:roundedCorners val="${c.like?.frame.rounded === true ? 1 : 0}"/><c:chart>${titleXml(c, paint, sz.title)}<c:autoTitleDeleted val="${c.title === null ? 1 : 0}"/>`,
    `<c:plotArea><c:layout/>${plotXml(c, sers)}${axesXml(c, paint, sz.text)}<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:plotArea>`,
    `${legend}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>`,
    `${backdrop}${txPr(paint, sz.text, c.like?.value?.text ?? c.like?.category?.text ?? null)}`,
    c.book === null
      ? ""
      : `<c:externalData r:id="${c.book}"><c:autoUpdate val="0"/></c:externalData>`,
    `</c:chartSpace>`,
  ].join("");
}
