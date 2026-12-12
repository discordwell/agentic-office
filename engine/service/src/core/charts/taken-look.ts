// The look a new chart takes from a chart the file holds (ECMA-376 Part 1): its title's size, weight, colour and face
// as the title draws them, each axis's gridlines, tick marks and line, and whether its series label their values.
import { attr, bool, int, kid, kids } from "../sml/xml.ts";
import { childElements, elementRange } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { ChartAxis, ChartRead } from "./model.ts";
import { A, CHART } from "./read.ts";
import { chartTextSizes } from "./text-sizes.ts";

export interface TitleLook {
  /** Hundredths of a point. */
  readonly sz: number;
  readonly bold: boolean;
  /** Its colour element, in prefix a:. */
  readonly colour: string;
  /** Its a:latin typeface; null where none is stated, so the theme's body face. */
  readonly face: string | null;
}

export interface AxisLook {
  /** c:majorTickMark: none, in, out or cross. */
  readonly ticks: string;
  readonly gridlines: boolean;
  /** Its line, each part null where none is stated (a colour element in prefix a:, a width in EMU); null: none. */
  readonly line: { readonly colour: string | null; readonly w: number | null } | null;
}

export interface TakenLook {
  /** null where it draws no title. */
  readonly title: TitleLook | null;
  /** null where it draws no such axis, as a pie. */
  readonly category: AxisLook | null;
  readonly value: AxisLook | null;
  /** Its series draw their values as labels. */
  readonly labels: boolean;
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
function defaults(t: XmlTokens, body: number | undefined): number | undefined {
  const p = body === undefined ? undefined : kids(t, body, "p", A)[0];
  const ppr = p === undefined ? undefined : kid(t, p, "pPr", A);
  return ppr === undefined ? undefined : kid(t, ppr, "defRPr", A);
}

/** The run properties a title's text draws with, nearest first: its first run's, its paragraph's, its, the chart's. */
function titleProps(t: XmlTokens, title: number): number[] {
  const tx = kid(t, title, "tx", CHART);
  const rich = tx === undefined ? undefined : kid(t, tx, "rich", CHART);
  const p = rich === undefined ? undefined : kids(t, rich, "p", A)[0];
  const run = p === undefined ? undefined : kids(t, p, "r", A)[0];
  return [
    run === undefined ? undefined : kid(t, run, "rPr", A),
    defaults(t, rich),
    defaults(t, kid(t, title, "txPr", CHART)),
    defaults(t, kid(t, t.root, "txPr", CHART)),
  ].filter((x): x is number => x !== undefined);
}

/**
 * The title's look. Unstated, a title is bold and in the text colour tx1 (inference: PowerPoint, Excel and
 * LibreOffice draw a chart title with no weight or colour of its own so).
 */
function titleLook(t: XmlTokens, read: ChartRead): TitleLook | null {
  const chart = kid(t, t.root, "chart", CHART);
  const title = chart === undefined ? undefined : kid(t, chart, "title", CHART);
  if (title === undefined) return null;
  const props = titleProps(t, title);
  const b = props.map((p) => attr(t, p, "b")).find((v) => v !== undefined);
  const latin = props.map((p) => kid(t, p, "latin", A)).find((l) => l !== undefined);
  return {
    sz: chartTextSizes(t, read).find((s) => s.part === "title")?.sz ?? 1800,
    bold: bool(b, true),
    colour: props.map((p) => colourOf(t, p)).find((c) => c !== null) ?? `<a:schemeClr val="tx1"/>`,
    face: latin === undefined ? null : (attr(t, latin, "typeface") ?? null),
  };
}

/** An axis's look; with no c:majorTickMark it draws cross, the schema's default. */
function axisLook(t: XmlTokens, a: ChartAxis | undefined): AxisLook | null {
  if (a === undefined || a.deleted) return null;
  const tick = kid(t, a.el, "majorTickMark", CHART);
  const sp = kid(t, a.el, "spPr", CHART);
  const ln = sp === undefined ? undefined : kid(t, sp, "ln", A);
  return {
    ticks: tick === undefined ? "cross" : (attr(t, tick, "val") ?? "cross"),
    gridlines: kid(t, a.el, "majorGridlines", CHART) !== undefined,
    line:
      ln === undefined
        ? { colour: null, w: null }
        : kid(t, ln, "noFill", A) !== undefined
          ? null
          : { colour: colourOf(t, ln), w: int(attr(t, ln, "w")) },
  };
}

export function takenLook(t: XmlTokens, read: ChartRead): TakenLook {
  return {
    title: titleLook(t, read),
    category: axisLook(
      t,
      read.axes.find((a) => a.kind === "category" || a.kind === "date"),
    ),
    value: axisLook(
      t,
      read.axes.find((a) => a.kind === "value"),
    ),
    labels: read.series.some((s) => s.showsValues),
  };
}
