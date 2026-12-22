// An axis' title set in place (ECMA-376 Part 1): other words in the look it has (title-words.ts), a new one in the
// chart's own axis look, or none.
import { attr, kid } from "../sml/xml.ts";
import { childElements, elementRange, localName, tagName } from "../xml/access.ts";
import { spliceXml, type XmlSplice } from "../xml/patch.ts";
import { tokenizeXml, type XmlTokens } from "../xml/tokenize.ts";
import { secondValueAxis } from "./combine.ts";
import { axisTitleXml } from "./new.ts";
import type { Paint } from "./paint.ts";
import { A, CHART, readChart } from "./read.ts";
import { chartTextSizes } from "./text-sizes.ts";
import { titleWords } from "./title-words.ts";

/** An axis's children after its title, in the schema's order. */
const AFTER_TITLE = ["numFmt", "majorTickMark", "minorTickMark", "tickLblPos", "spPr", "txPr", "crossAx"];

/** The side an axis stands at, its c:axPos. */
export const sideOf = (t: XmlTokens, axis: number): string | undefined => {
  const pos = kid(t, axis, "axPos", CHART);
  return pos === undefined ? undefined : attr(t, pos, "val");
};

export interface TitleAs {
  readonly paint: Paint;
  /** A new title's size in hundredths of a point. */
  readonly sz: number;
  /** The side the axis stands at once changed. */
  readonly side: string | undefined;
  /** Written anew, not in the look it has: its axis turns. */
  readonly anew?: boolean;
}

/** The splices that give `axis` the title `text`; null takes it off. */
export function axisTitleSplices(t: XmlTokens, axis: number, text: string | null, as: TitleAs): XmlSplice[] {
  const old = kid(t, axis, "title", CHART);
  if (text === null) return old === undefined ? [] : [{ ...elementRange(t, old), text: "" }];
  const words = old === undefined || as.anew === true ? null : titleWords(t, old, text);
  if (words !== null) return words;
  const xml = axisTitleXml(text, as.paint, as.sz, as.side === "l" || as.side === "r").replace(
    "<c:title>",
    `<c:title xmlns:c="${CHART}" xmlns:a="${A}">`,
  );
  if (old !== undefined) return [{ ...elementRange(t, old), text: xml }];
  const next = childElements(t, axis).find((k) => AFTER_TITLE.includes(localName(tagName(t, k))));
  const at = next === undefined ? (t.start[t.pair[axis] ?? axis] ?? 0) : elementRange(t, next).from;
  return [{ from: at, to: at, text: xml }];
}

/** A chart part's text with its second value axis titled `text`, at its first one's size; null takes the title off. */
export function secondTitled(xml: string, text: string | null, paint: Paint): string {
  const r = tokenizeXml(xml);
  if (!r.ok) return xml;
  const t = r.tokens;
  const read = readChart(t);
  const axis = secondValueAxis(t, read);
  if (axis === null) return xml;
  const sizes = chartTextSizes(t, read);
  const sz = (sizes.find((s) => s.part === "value axis title") ?? sizes.find((s) => s.part === "value axis"))?.sz ?? 1000;
  return spliceXml(xml, axisTitleSplices(t, axis.el, text, { paint, sz, side: "r" }));
}
