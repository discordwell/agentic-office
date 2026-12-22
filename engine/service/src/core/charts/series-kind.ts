// A series drawn as another kind (ECMA-376 Part 1): its number, name, points and labels stay, its colour goes from the
// fill of a column or an area to the stroke of a line and back, and what only the old kind has is taken off.
import type { ChartSeriesKind } from "@agentic-office/types";
import { CHART } from "../sml/strict.ts";
import { attr, descendants, kid } from "../sml/xml.ts";
import { childElements, elementRange, localName, tagName } from "../xml/access.ts";
import type { XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { A } from "./read.ts";

const FILLS = new Set(["noFill", "solidFill", "gradFill", "pattFill"]);
/** What one kind's series holds and another's may not. */
const OWN = ["invertIfNegative", "pictureOptions", "marker", "dPt", "shape", "smooth", "extLst"];
/** Where a series' own marks go: before the first of these. */
const DATA = ["dLbls", "trendline", "errBars", "cat", "val"];

/** The fill a series draws in, of a line's stroke or of its shape; "" for the chart's automatic one. */
function fillOf(t: XmlTokens, sp: number | undefined): string {
  const ln = sp === undefined ? undefined : kid(t, sp, "ln", A);
  const at = (holder: number | undefined): string | undefined => {
    const f = holder === undefined ? undefined : childElements(t, holder).find((k) => FILLS.has(localName(tagName(t, k))));
    if (f === undefined || localName(tagName(t, f)) === "noFill") return undefined;
    const r = elementRange(t, f);
    return t.source.slice(r.from, r.to);
  };
  return at(sp) ?? at(ln) ?? "";
}

/** Where a value's label sits on each kind; null where the application places it. */
const LABEL_AT: Readonly<Record<ChartSeriesKind, string | null>> = { column: "outEnd", line: "t", area: null };

/** The splices that draw the series `ser` as `kind`, among columns that are `stacked` or not. */
export function asKind(t: XmlTokens, ser: number, kind: ChartSeriesKind, stacked: boolean): XmlSplice[] {
  const name = tagName(t, ser);
  const p = name.slice(0, name.length - "ser".length);
  const sp = kid(t, ser, "spPr", CHART);
  const fill = fillOf(t, sp);
  const a = /^<([^:\s>]+:)?/u.exec(fill)?.[1] ?? "";
  // What its c:spPr binds, where the part binds DrawingML there and nowhere above.
  const bound = sp === undefined ? "" : t.source.slice(t.nameEnd[sp] ?? 0, (t.start[sp + 1] ?? 0) - 1);
  const shape =
    fill === "" ? "" : kind === "line" ? `<${p}spPr${bound}><${a}ln w="28575" cap="rnd">${fill}<${a}round/></${a}ln></${p}spPr>` : `<${p}spPr${bound}>${fill}</${p}spPr>`;
  const marks = kind === "line" ? `<${p}marker><${p}symbol val="none"/></${p}marker>` : kind === "column" ? `<${p}invertIfNegative val="0"/>` : "";
  const put = (at: number, text: string): XmlSplice[] => (text === "" ? [] : [{ from: at, to: at, text }]);
  const data = childElements(t, ser).find((k) => DATA.includes(localName(tagName(t, k))));
  const [before, end] = [data === undefined ? undefined : elementRange(t, data).from, t.start[t.pair[ser] ?? ser] ?? 0];
  const at = LABEL_AT[kind];
  const place = at === null || (kind === "column" && stacked) ? "" : `<${p}dLblPos val="${at}"/>`;
  const labels = kid(t, ser, "dLbls", CHART);
  return [
    ...(sp === undefined ? put(before ?? end, shape + marks) : [{ ...elementRange(t, sp), text: shape + marks }]),
    ...OWN.flatMap((k) =>
      childElements(t, ser).flatMap((c) => (localName(tagName(t, c)) === k ? [{ ...elementRange(t, c), text: "" }] : [])),
    ),
    ...(labels === undefined ? [] : descendants(t, labels, "dLblPos", CHART).filter((k) => attr(t, k, "val") !== undefined)).map((k) => ({ ...elementRange(t, k), text: place })),
    ...(kind === "line" ? put(end, `<${p}smooth val="0"/>`) : []),
  ];
}
