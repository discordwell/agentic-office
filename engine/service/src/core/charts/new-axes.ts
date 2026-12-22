// The axes of a new chart part (ECMA-376 Part 1): gridlines across the values, no tick marks and grey labels, or the
// gridlines, tick marks, lines, labels and titles of a chart the file holds (taken-look.ts). A chart with a value below
// zero puts its category labels at the low end, clear of the bars.
import { escapeAttribute } from "../xml/escape.ts";
import type { NewChart } from "./new.ts";
import { axisTitleXml, textXml } from "./new-text.ts";
import type { Paint } from "./paint.ts";
import type { AxisLook, LineLook, TextLook } from "./taken-look.ts";

const attr = (s: string): string => escapeAttribute(s, '"');
const NO_LINE = `<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>`;

/** The a:ln a line look states; "" where it states nothing, so the application draws its own. */
export function strokeXml({ colour, w, dash }: LineLook): string {
  if (colour === null && w === null && dash === null) return "";
  const fill = colour === null ? "" : `<a:solidFill>${colour}</a:solidFill>`;
  return `<a:ln${w === null ? "" : ` w="${w}"`}>${fill}${dash === null ? "" : `<a:prstDash val="${attr(dash)}"/>`}</a:ln>`;
}

/** The c:spPr of an axis line or a gridline: none, or what it states. */
function lineXml(l: LineLook | null): string {
  if (l === null) return NO_LINE;
  const ln = strokeXml(l);
  return ln === "" ? "" : `<c:spPr>${ln}</c:spPr>`;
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
  c.tickLabels ?? (c.series.some((s) => s.values.points.some((v) => v !== null && v < 0)) ? "low" : "nextTo");

/** How a new chart's own axis looks where no chart of the file gives it. */
interface OwnAxis {
  readonly gridlines: boolean;
  readonly ticks: "none" | "out";
  readonly line: string;
}

/** What an axis says of its look, in the schema's order. */
interface Dressed {
  readonly grid: string;
  readonly title: string;
  readonly ticks: string;
  /** Its line, then its labels' text. */
  readonly tail: string;
}

function dressedAxis(c: NewChart, paint: Paint, sz: number, look: AxisLook | null | undefined, own: OwnAxis, title: { readonly text: string | null | undefined; readonly left: boolean }): Dressed {
  const faces = c.faces ?? {};
  const ruled = `<c:majorGridlines><c:spPr><a:ln w="9525">${paint.rule}</a:ln></c:spPr></c:majorGridlines>`;
  const grid = look == null ? (own.gridlines ? ruled : "") : look.gridlines === null ? "" : `<c:majorGridlines>${lineXml(look.gridlines)}</c:majorGridlines>`;
  const mark = (name: string, val: string | null): string => (val === null ? "" : `<c:${name} val="${attr(val)}"/>`);
  // An axis title the other chart has none of is as its axis's labels are, and plain.
  const plain: TextLook | null = look?.text == null ? null : { ...look.text, bold: false };
  return {
    grid,
    title: title.text == null ? "" : axisTitleXml(title.text, paint, sz, title.left, look?.title ?? plain, faces),
    ticks: look == null ? `${mark("majorTickMark", own.ticks)}${mark("minorTickMark", "none")}` : `${mark("majorTickMark", look.ticks)}${mark("minorTickMark", look.minor)}`,
    tail: `${look == null ? own.line : lineXml(look.line)}${textXml(paint, sz, look?.text, faces)}`,
  };
}

export function axesXml(c: NewChart, paint: Paint, sz: number): string {
  if (c.kind === "pie") return "";
  const scatter = c.kind === "scatter";
  const [cat, val] = c.kind === "bar" ? ["l", "b"] : ["b", "l"];
  const line = `<c:spPr><a:ln w="9525">${paint.rule}</a:ln></c:spPr>`;
  const bare = c.onLabels === true && !scatter;
  const across = dressedAxis(c, paint, sz, c.like?.category, { gridlines: false, ticks: scatter ? "out" : "none", line }, { text: c.axes?.categories, left: cat === "l" });
  const up = dressedAxis(c, paint, sz, c.like?.value, { gridlines: !bare, ticks: "none", line: NO_LINE }, { text: c.axes?.values, left: val === "l" });
  // A bar chart draws its first category at the top unless asked for the bottom: its category axis runs down, and the
  // value axis crosses it at its maximum, so the values stay at the bottom.
  const down = c.kind === "bar" && c.firstAt !== "bottom";
  const head = (id: number, pos: string | undefined, orientation: string, off: boolean): string =>
    `<c:axId val="${id}"/><c:scaling><c:orientation val="${orientation}"/></c:scaling><c:delete val="${off ? 1 : 0}"/><c:axPos val="${pos ?? "b"}"/>`;
  const acrossFormat = `<c:numFmt formatCode="${attr(c.categories?.formatCode ?? "General")}" sourceLinked="1"/>`;
  const acrossXml = `${head(500_000_001, cat, down ? "maxMin" : "minMax", false)}${across.grid}${across.title}${acrossFormat}${across.ticks}<c:tickLblPos val="${labelsAt(c)}"/>${across.tail}<c:crossAx val="500000002"/><c:crosses val="autoZero"/>`;
  const upXml = `${head(500_000_002, val, "minMax", bare)}${bare ? "" : up.grid}${up.title}${valueFormat(c)}${up.ticks}<c:tickLblPos val="nextTo"/>${up.tail}<c:crossAx val="500000001"/><c:crosses val="${down ? "max" : "autoZero"}"/><c:crossBetween val="${scatter ? "midCat" : "between"}"/>`;
  return scatter
    ? `<c:valAx>${acrossXml}<c:crossBetween val="midCat"/></c:valAx><c:valAx>${upXml}</c:valAx>`
    : `<c:catAx>${acrossXml}<c:auto val="${c.categories?.hours === true ? 0 : 1}"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx><c:valAx>${upXml}</c:valAx>`;
}
