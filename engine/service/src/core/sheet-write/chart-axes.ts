// A changed chart's axis titles and value format and where the labels of the axis across sit, written into its part in
// place. The axis across is the category or date axis, or a scatter's value axis at the bottom or top; the axis up is
// the other value axis.
import type { ChartTickLabels, PartName } from "@agentic-office/types";
import { axisFormatSplice, axisTitleXml, paintOf } from "../charts/index.ts";
import type { PartPlan } from "../deck-write/parts.ts";
import { childNamed } from "../refs/sheet-xml.ts";
import { CHART } from "../sml/strict.ts";
import { attributesOf, childElements, elementRange, localName, tagName } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";

const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
/** An axis's children after its title, in the schema's order (ECMA-376 Part 1). */
const AFTER_TITLE = [
  "numFmt",
  "majorTickMark",
  "minorTickMark",
  "tickLblPos",
  "spPr",
  "txPr",
  "crossAx",
];

/** What an edit sets on the axes; undefined keeps it, null takes a title off. */
export interface AxesEdit {
  readonly axes?: { readonly categories?: string | null; readonly values?: string | null };
  readonly numberFormat?: string | null;
  /** Where the labels of the axis across sit. */
  readonly tickLabels?: ChartTickLabels;
}
/** An axis's children after its c:tickLblPos (ECMA-376 Part 1): crossAx is always there. */
const AFTER_LABELS = ["spPr", "txPr", "crossAx"];

/** The axis's c:tickLblPos set to `at`, its other children kept. */
function setTickLabels(
  plan: PartPlan,
  part: PartName,
  t: XmlTokens,
  ax: number,
  at: ChartTickLabels,
): void {
  const text = `<c:tickLblPos xmlns:c="${CHART}" val="${at}"/>`;
  const old = childNamed(t, ax, "tickLblPos");
  const val = old === undefined ? undefined : attributesOf(t, old).find((a) => a.name === "val");
  if (val !== undefined) plan.splice(part, { from: val.valueStart, to: val.valueEnd, text: at });
  else if (old !== undefined) plan.splice(part, { ...elementRange(t, old), text });
  else {
    const next = childElements(t, ax).find((k) => AFTER_LABELS.includes(localName(tagName(t, k))));
    const from = next === undefined ? (t.start[t.pair[ax] ?? ax] ?? 0) : elementRange(t, next).from;
    plan.splice(part, { from, to: from, text });
  }
}

/** `text` put in place of `local` among `el`'s children, or before the first of `after`; "" takes it off. */
function putChild(
  plan: PartPlan,
  part: PartName,
  t: XmlTokens,
  el: number,
  local: string,
  text: string,
): void {
  const old = childNamed(t, el, local);
  if (old !== undefined) {
    plan.splice(part, { ...elementRange(t, old), text });
    return;
  }
  if (text === "") return;
  const next = childElements(t, el).find((k) => AFTER_TITLE.includes(localName(tagName(t, k))));
  const at = next === undefined ? (t.start[t.pair[el] ?? el] ?? 0) : elementRange(t, next).from;
  plan.splice(part, { from: at, to: at, text });
}

const posOf = (t: XmlTokens, k: number): string | undefined => {
  const pos = childNamed(t, k, "axPos");
  return pos === undefined ? undefined : attributesOf(t, pos).find((a) => a.name === "val")?.raw;
};

/** The axis titles, the value axis's format and the labels' place an edit sets. */
export function setAxes(
  plan: PartPlan,
  part: PartName,
  t: XmlTokens,
  area: number,
  e: AxesEdit,
  themed: boolean,
): void {
  const axes = childElements(t, area);
  const named = (k: number, locals: readonly string[]): boolean =>
    locals.includes(localName(tagName(t, k)));
  const across =
    axes.find((k) => named(k, ["catAx", "dateAx"])) ??
    axes.find((k) => named(k, ["valAx"]) && (posOf(t, k) === "b" || posOf(t, k) === "t"));
  const up = axes.find((k) => named(k, ["valAx"]) && k !== across);
  const paint = paintOf(themed);
  const titled = (ax: number, text: string): string =>
    axisTitleXml(text, paint, 1000, posOf(t, ax) === "l").replace(
      "<c:title>",
      `<c:title xmlns:c="${CHART}" xmlns:a="${A}">`,
    );
  const sets = [
    { ax: across, text: e.axes?.categories },
    { ax: up, text: e.axes?.values },
  ];
  for (const s of sets)
    if (s.ax !== undefined && s.text !== undefined)
      putChild(plan, part, t, s.ax, "title", s.text === null ? "" : titled(s.ax, s.text));
  if (up !== undefined && e.numberFormat !== undefined)
    plan.splice(part, axisFormatSplice(t, up, e.numberFormat));
  if (across !== undefined && e.tickLabels !== undefined)
    setTickLabels(plan, part, t, across, e.tickLabels);
}
