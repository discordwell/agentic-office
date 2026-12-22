// The look a new chart takes from a chart the file holds (ECMA-376 Part 1): its title's size, weight, colour and face
// as the title draws them; each axis's gridlines, tick marks, line and label text; the text of its data labels and
// legend; and its frame's corners and border. A text's size and colour are as the chart draws them, its own else the chart's, else the default, so
// the new chart can state each one and every reader draws it as Office draws the old one.
import { attr, bool, int, kid, kids } from "../sml/xml.ts";
import { childElements, elementRange } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { ChartAxis, ChartRead } from "./model.ts";
import { A, CHART } from "./read.ts";
import { chartTextSizes, type ChartTextSize } from "./text-sizes.ts";

/** A text's size and colour as the chart draws it. */
export interface TextLook {
  /** Hundredths of a point. */
  readonly sz: number;
  /** Its colour element, in prefix a:; null where none is stated, so the text colour tx1. */
  readonly colour: string | null;
}

export interface TitleLook extends TextLook {
  readonly bold: boolean;
  /** Its a:latin typeface; null where none is stated, so the theme's body face. */
  readonly face: string | null;
}

export interface AxisLook {
  /** c:majorTickMark and c:minorTickMark: none, in, out or cross. */
  readonly ticks: string;
  readonly minor: string;
  readonly gridlines: boolean;
  /** Its line, each part null where none is stated (a colour element in prefix a:, a width in EMU); null: none. */
  readonly line: { readonly colour: string | null; readonly w: number | null } | null;
  /** Its labels' text; null where it draws no labels. */
  readonly text: TextLook | null;
}

export interface TakenLook {
  /** null where it draws no title. */
  readonly title: TitleLook | null;
  /** null where it draws no such axis, as a pie. */
  readonly category: AxisLook | null;
  readonly value: AxisLook | null;
  /** Its series draw their values as labels. */
  readonly labels: boolean;
  /** Its data labels' and its legend's text; where it draws none, its own text's at large. */
  readonly labelText: TextLook;
  readonly legend: TextLook;
  readonly frame: FrameLook;
}

/** The chart area's frame. */
export interface FrameLook {
  /** c:roundedCorners; with none, Excel draws the corners round (seen in its drawing of such a workbook). */
  readonly rounded: boolean;
  /** Its border, as an axis's line. */
  readonly line: AxisLook["line"];
}

/** The colour element of `holder`'s a:solidFill, in prefix a:; null where it has none. */
function colourOf(t: XmlTokens, holder: number): string | null {
  const fill = kid(t, holder, "solidFill", A);
  const clr = fill === undefined ? undefined : childElements(t, fill)[0];
  if (clr === undefined) return null;
  const r = elementRange(t, clr);
  return t.source.slice(r.from, r.to).replace(/<(\/?)(?:[\w.-]+:)?/gu, "<$1a:");
}

/** A text body's first paragraph's default run properties. */
export function defaults(t: XmlTokens, body: number | undefined): number | undefined {
  const p = body === undefined ? undefined : kids(t, body, "p", A)[0];
  const ppr = p === undefined ? undefined : kid(t, p, "pPr", A);
  return ppr === undefined ? undefined : kid(t, ppr, "defRPr", A);
}

/** The chart's own text properties, which every text with none of its own draws with. */
const chartProps = (t: XmlTokens): number | undefined => defaults(t, kid(t, t.root, "txPr", CHART));

/** Where the chart states how every text with none of its own draws, and where a title does for all its words. */
export const chartTextDefaults = (t: XmlTokens): number[] => [chartProps(t)].filter((x) => x !== undefined);
export function titleTextDefaults(t: XmlTokens, title: number): number[] {
  const tx = kid(t, title, "tx", CHART);
  const rich = tx === undefined ? undefined : kid(t, tx, "rich", CHART);
  return [defaults(t, rich), defaults(t, kid(t, title, "txPr", CHART))].filter((x) => x !== undefined);
}

/** The run properties a title's text draws with, nearest first: its first run's, its paragraph's, its, the chart's. */
function titleProps(t: XmlTokens, title: number): number[] {
  const tx = kid(t, title, "tx", CHART);
  const rich = tx === undefined ? undefined : kid(t, tx, "rich", CHART);
  const p = rich === undefined ? undefined : kids(t, rich, "p", A)[0];
  const run = p === undefined ? undefined : kids(t, p, "r", A)[0];
  const own = run === undefined ? undefined : kid(t, run, "rPr", A);
  return [...(own === undefined ? [] : [own]), ...titleTextDefaults(t, title), ...chartTextDefaults(t)];
}

/** The first colour `props` state, nearest first; null where none does. */
const firstColour = (t: XmlTokens, props: readonly number[]): string | null =>
  props.map((p) => colourOf(t, p)).find((c) => c !== null) ?? null;

/**
 * The title's look. Unstated, a title draws in the text colour tx1 at 18 pt, and plain: PowerPoint drew such a title
 * plain beside a new chart's bold one (seen in its drawing of a deck holding both), though LibreOffice draws it bold;
 * the new chart states its weight, so both draw it as PowerPoint draws the old one.
 */
function titleLook(t: XmlTokens, sizes: readonly ChartTextSize[]): TitleLook | null {
  const chart = kid(t, t.root, "chart", CHART);
  const title = chart === undefined ? undefined : kid(t, chart, "title", CHART);
  if (title === undefined) return null;
  const props = titleProps(t, title);
  const b = props.map((p) => attr(t, p, "b")).find((v) => v !== undefined);
  const latin = props.map((p) => kid(t, p, "latin", A)).find((l) => l !== undefined);
  return {
    sz: sizes.find((s) => s.part === "title")?.sz ?? 1800,
    bold: bool(b, false),
    colour: firstColour(t, props),
    face: latin === undefined ? null : (attr(t, latin, "typeface") ?? null),
  };
}

/** The text of a part the chart draws on `els`: its size as drawn, its colour its own else the chart's. */
function textLook(t: XmlTokens, size: ChartTextSize | undefined): TextLook | null {
  if (size === undefined) return null;
  const own = size.els.map((el) => defaults(t, kid(t, el, "txPr", CHART)));
  const props = [...own, chartProps(t)].filter((x): x is number => x !== undefined);
  return { sz: size.sz, colour: firstColour(t, props) };
}

/** The text a part the chart lacks would draw: the chart's own size and colour, else 10 pt in the text colour. */
function baseText(t: XmlTokens): TextLook {
  const props = chartProps(t);
  return {
    sz: (props === undefined ? null : int(attr(t, props, "sz"))) ?? 1000,
    colour: props === undefined ? null : colourOf(t, props),
  };
}

/** The line of `holder`'s c:spPr: null for none, each part null where none is stated, so the application's. */
function lineOf(t: XmlTokens, holder: number): AxisLook["line"] {
  const sp = kid(t, holder, "spPr", CHART);
  const ln = sp === undefined ? undefined : kid(t, sp, "ln", A);
  if (ln === undefined) return { colour: null, w: null };
  return kid(t, ln, "noFill", A) !== undefined
    ? null
    : { colour: colourOf(t, ln), w: int(attr(t, ln, "w")) };
}

/** An axis's look; with no c:majorTickMark or c:minorTickMark it draws cross, the schema's default. */
function axisLook(
  t: XmlTokens,
  a: ChartAxis | undefined,
  sizes: readonly ChartTextSize[],
): AxisLook | null {
  if (a === undefined || a.deleted) return null;
  const mark = (name: string): string => {
    const el = kid(t, a.el, name, CHART);
    return el === undefined ? "cross" : (attr(t, el, "val") ?? "cross");
  };
  return {
    ticks: mark("majorTickMark"),
    minor: mark("minorTickMark"),
    gridlines: kid(t, a.el, "majorGridlines", CHART) !== undefined,
    line: lineOf(t, a.el),
    text: textLook(
      t,
      sizes.find((s) => s.els.includes(a.el) && s.part === `${a.kind} axis`),
    ),
  };
}

export function takenLook(t: XmlTokens, read: ChartRead): TakenLook {
  const sizes = chartTextSizes(t, read);
  return {
    title: titleLook(t, sizes),
    category: axisLook(
      t,
      read.axes.find((a) => a.kind === "category" || a.kind === "date"),
      sizes,
    ),
    value: axisLook(
      t,
      read.axes.find((a) => a.kind === "value"),
      sizes,
    ),
    labels: read.series.some((s) => s.showsValues),
    labelText:
      textLook(
        t,
        sizes.find((s) => s.part === "data labels"),
      ) ?? baseText(t),
    legend:
      textLook(
        t,
        sizes.find((s) => s.part === "legend"),
      ) ?? baseText(t),
    frame: {
      rounded: (() => {
        const r = kid(t, t.root, "roundedCorners", CHART);
        return r === undefined || bool(attr(t, r, "val"), true);
      })(),
      line: lineOf(t, t.root),
    },
  };
}
