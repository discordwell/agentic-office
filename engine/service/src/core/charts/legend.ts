// Where a chart's legend sits, for a deck's chart and a worksheet's, written as Office's own Legend choice writes it
// (ECMA-376 Part 1): c:legendPos on the legend it has, which keeps its entries, overlay and text, its c:layout, a place
// set by hand, taken off so that it sits where asked; a new c:legend right after the plot area; or none.
import type { ChartLegendAt } from "@agentic-office/types";
import { elementRange, tagName } from "../xml/access.ts";
import type { XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { kid } from "../sml/xml.ts";
import { boundPrefix } from "./colours.ts";
import { A, CHART } from "./read.ts";

/** Office's words for a legend's place, by the value the file holds. */
export const LEGEND_WORDS: Readonly<Record<ChartLegendAt, string>> = {
  r: "right",
  t: "top",
  l: "left",
  b: "bottom",
  tr: "top right",
};
/** A c:legendPos in those words; one the schema does not name as it stands. */
export const legendWords = (pos: string): string => Object.entries(LEGEND_WORDS).find(([p]) => p === pos)?.[1] ?? pos;

/** A new legend's text at `sz` hundredths of a point, in the chart's own colour and face. */
function textXml(t: XmlTokens, c: string, sz: number | null): string {
  if (sz === null) return "";
  const bound = boundPrefix(t, A);
  const a = bound ?? "a:";
  const ns = bound === null ? ` xmlns:a="${A}"` : "";
  return `<${c}txPr${ns}><${a}bodyPr/><${a}lstStyle/><${a}p><${a}pPr><${a}defRPr sz="${sz}"/></${a}pPr><${a}endParaRPr lang="en-US"/></${a}p></${c}txPr>`;
}

/** The splices that put the chart's legend at `at`, a new one's text at `sz`, or take it off for null. */
export function legendSplices(t: XmlTokens, at: ChartLegendAt | null, sz: number | null = null): XmlSplice[] {
  const chart = kid(t, t.root, "chart", CHART);
  if (chart === undefined) return [];
  const c = tagName(t, chart).replace(/[^:]*$/u, "");
  const old = kid(t, chart, "legend", CHART);
  if (at === null) return old === undefined ? [] : [{ ...elementRange(t, old), text: "" }];
  const pos = `<${c}legendPos val="${at}"/>`;
  const whole = `<${c}legend>${pos}<${c}overlay val="0"/>${textXml(t, c, sz)}</${c}legend>`;
  if (old === undefined) {
    const area = kid(t, chart, "plotArea", CHART);
    const from = area === undefined ? (t.start[chart + 1] ?? 0) : elementRange(t, area).to;
    return [{ from, to: from, text: whole }];
  }
  if (t.pair[old] === old) return [{ ...elementRange(t, old), text: whole }];
  const [was, layout] = [kid(t, old, "legendPos", CHART), kid(t, old, "layout", CHART)];
  const first = t.start[old + 1] ?? 0;
  return [
    { ...(was === undefined ? { from: first, to: first } : elementRange(t, was)), text: pos },
    ...(layout === undefined ? [] : [{ ...elementRange(t, layout), text: "" }]),
  ];
}
