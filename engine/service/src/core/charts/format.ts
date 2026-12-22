// A chart's number formats, read and written in place for a worksheet's chart and a slide's alike (ECMA-376 Part 1):
// the values' own, which their caches hold and a part linked to its source draws, and the c:numFmt of the value axis
// and of the data labels that draw values. A code is fixed (sourceLinked 0); null links a part to its values' own
// format again, `source` written as the code a reader that does not follow the link uses.
import { CHART } from "../sml/strict.ts";
import { attr, bool, kid, kids } from "../sml/xml.ts";
import { childElements, elementRange, localName, tagName } from "../xml/access.ts";
import { escapeAttribute } from "../xml/escape.ts";
import type { XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { ChartRead } from "./model.ts";
import { onFirst } from "./read.ts";

/** An axis's children after c:numFmt, in the schema's order. */
const AXIS_AFTER = ["majorTickMark", "minorTickMark", "tickLblPos", "spPr", "txPr", "crossAx"];
/** A c:dLbls's or c:dLbl's children after c:numFmt; a c:dLbls's own c:dLbl come before it. */
const LABELS_AFTER = [
  "spPr",
  "txPr",
  "dLblPos",
  "showLegendKey",
  "showVal",
  "showCatName",
  "showSerName",
  "showPercent",
  "showBubbleSize",
  "separator",
  "showLeaderLines",
  "leaderLines",
  "extLst",
];

export interface ValueFormats {
  /** The values' own code, the cache's of the first series on the first value axis; "General" where it names none. */
  readonly own: string;
  /** The value axis's fixed code; null when it draws the values' own, or no value axis is drawn. */
  readonly axis: string | null;
  /** The first fixed code of data labels that draw values; null when they draw the values' own, or none do. */
  readonly labels: string | null;
}

/** `el`'s c:numFmt as `code`, or one put before the first child of `after`. */
function numFmtSplice(
  t: XmlTokens,
  el: number,
  code: string | null,
  source: string,
  after: readonly string[],
): XmlSplice {
  const name = tagName(t, el);
  const p = name.slice(0, name.length - localName(name).length);
  const text =
    code === null
      ? `<${p}numFmt formatCode="${escapeAttribute(source, '"')}" sourceLinked="1"/>`
      : `<${p}numFmt formatCode="${escapeAttribute(code, '"')}" sourceLinked="0"/>`;
  const children = childElements(t, el);
  const old = children.find((k) => localName(tagName(t, k)) === "numFmt");
  if (old !== undefined) return { ...elementRange(t, old), text };
  const next = children.find((k) => after.includes(localName(tagName(t, k))));
  const at = next === undefined ? (t.start[t.pair[el] ?? el] ?? 0) : elementRange(t, next).from;
  return { from: at, to: at, text };
}

export const axisFormatSplice = (
  t: XmlTokens,
  axis: number,
  code: string | null,
  source = "General",
): XmlSplice => numFmtSplice(t, axis, code, source, AXIS_AFTER);

export const drawsValues = (t: XmlTokens, el: number): boolean => {
  const v = kid(t, el, "showVal", CHART);
  return v !== undefined && bool(attr(t, v, "val"), true);
};

/** The c:dLbls of `holders` (plots and series) that draw values, and their points' own c:dLbl that do. */
export function valueLabels(t: XmlTokens, holders: readonly number[]): number[] {
  return holders.flatMap((h) => {
    const d = kid(t, h, "dLbls", CHART);
    if (d === undefined) return [];
    const points = kids(t, d, "dLbl", CHART).filter((l) => drawsValues(t, l));
    return [...(drawsValues(t, d) ? [d] : []), ...points];
  });
}

/** A c:dLbls or c:dLbl given `code`, null for its values' own. */
export const labelFormatSplice = (
  t: XmlTokens,
  labels: number,
  code: string | null,
  source = "General",
): XmlSplice => numFmtSplice(t, labels, code, source, LABELS_AFTER);

/** Each data label of `holders` that draws values given `code`, so labels draw what the axis does. */
export const labelFormatSplices = (
  t: XmlTokens,
  holders: readonly number[],
  code: string | null,
  source = "General",
): XmlSplice[] =>
  valueLabels(t, holders).map((l) => labelFormatSplice(t, l, code, source));

function fixedOf(t: XmlTokens, el: number): string | null {
  const f = kid(t, el, "numFmt", CHART);
  if (f === undefined || bool(attr(t, f, "sourceLinked"), false)) return null;
  return attr(t, f, "formatCode") ?? null;
}

export function valueFormatsOf(t: XmlTokens, read: ChartRead): ValueFormats {
  const axis = read.axes.find((a) => a.kind === "value");
  // A series on the second axis draws its own values, whose format is its own.
  const first = onFirst(t, read);
  const holders = [...read.series, ...read.plots].map((x) => x.el).filter((el) => first.has(el));
  const own = read.series.find((s) => first.has(s.el))?.values.formatCode ?? "";
  return {
    own: own === "" ? "General" : own,
    axis: axis?.deleted === false && axis.format?.linked === false ? axis.format.code : null,
    labels:
      valueLabels(t, holders)
        .map((l) => fixedOf(t, l))
        .find((c) => c !== null) ?? null,
  };
}
