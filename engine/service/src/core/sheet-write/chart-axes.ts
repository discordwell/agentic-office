// A changed chart's axis titles and value format, where the labels of the axis across sit and the way its bars run,
// written into its part in place. The axis across is the category or date axis, or a scatter's value axis at the bottom
// or top; the axis up is the other value axis.
import type { ChartFirstAt, ChartLookIn, ChartTickLabels, PartName } from "@agentic-office/types";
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
  /** A bar chart's end for its first category. */
  readonly firstAt?: ChartFirstAt;
  /** The way its bars run from now on. */
  readonly turn?: BarsRun;
}
type BarsRun = NonNullable<ChartLookIn["turn"]>;
/** The sides a new chart's category axis and value axis stand at, by the way its bars run. */
const SIDES: Readonly<Record<BarsRun, readonly ["l" | "b", "l" | "b"]>> = { bar: ["l", "b"], column: ["b", "l"] };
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

/** The `val` of `el`'s child `local` set to `val`, where the child is there with one; false where it is not. */
function setVal(plan: PartPlan, part: PartName, t: XmlTokens, el: number, local: string, val: string): boolean {
  const k = childNamed(t, el, local);
  const a = k === undefined ? undefined : attributesOf(t, k).find((x) => x.name === "val");
  if (a !== undefined) plan.splice(part, { from: a.valueStart, to: a.valueEnd, text: val });
  return a !== undefined;
}

/**
 * A bar chart's first category put at the top (its category axis's orientation maxMin, the value axis crossing it at
 * its maximum, so the values stay at the bottom) or at the bottom (minMax, crossing at zero), as a new chart's are.
 */
function setFirstAt(
  plan: PartPlan,
  part: PartName,
  t: XmlTokens,
  [across, up]: readonly [number, number | undefined],
  at: ChartFirstAt,
): void {
  const scaling = childNamed(t, across, "scaling");
  const orientation = at === "top" ? "maxMin" : "minMax";
  // A scaling that states no orientation runs minMax; its orientation goes first among its children.
  if (scaling !== undefined && !setVal(plan, part, t, scaling, "orientation", orientation)) {
    const text = `<c:orientation xmlns:c="${CHART}" val="${orientation}"/>`;
    const first = childElements(t, scaling)[0];
    const name = tagName(t, scaling);
    if (first !== undefined) {
      const from = elementRange(t, first).from;
      plan.splice(part, { from, to: from, text });
    } else plan.splice(part, { ...elementRange(t, scaling), text: `<${name}>${text}</${name}>` });
  }
  if (up !== undefined) setVal(plan, part, t, up, "crosses", at === "top" ? "max" : "autoZero");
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

/** The first element down `locals` from `el`, each a child of the one before. */
const under = (t: XmlTokens, el: number, locals: readonly string[]): number | undefined =>
  locals.reduce<number | undefined>((k, local) => (k === undefined ? k : childNamed(t, k, local)), el);

/**
 * The words down `path` from `el`, an axis title's or an axis's labels, set level, or `up` the page as beside an axis at
 * the left. Words the file runs another way than by a rotation, as letters one over another, stay.
 */
function setWordsUp(plan: PartPlan, part: PartName, t: XmlTokens, el: number, path: readonly string[], up: boolean): void {
  const body = under(t, el, [...path, "bodyPr"]);
  if (body === undefined) return;
  const said = (name: string) => attributesOf(t, body).find((a) => a.name === name);
  const [rot, vert] = [said("rot"), said("vert")];
  if (vert !== undefined && vert.raw !== "horz") return;
  if (rot !== undefined) plan.splice(part, { from: rot.valueStart, to: rot.valueEnd, text: up ? "-5400000" : "0" });
  else if (up) {
    const at = t.nameEnd[body] ?? 0;
    plan.splice(part, { from: at, to: at, text: ` rot="-5400000"${vert === undefined ? ' vert="horz"' : ""}` });
  }
}

/**
 * The bars turned to run as `run` says: their c:barDir, each axis at the side a new chart's stands at, a title the edit
 * keeps along its axis, and labels level beside lying bars. A place measured for the plot or an axis title while the
 * bars ran the other way goes, so the application finds one.
 */
function turnBars(
  plan: PartPlan,
  part: PartName,
  t: XmlTokens,
  area: number,
  axes: readonly { readonly ax: number | undefined; readonly text: string | null | undefined }[],
  run: BarsRun,
): void {
  const plot = childNamed(t, area, "barChart");
  const dir = run === "bar" ? "bar" : "col";
  if (plot !== undefined && !setVal(plan, part, t, plot, "barDir", dir)) {
    const at = t.start[plot + 1] ?? 0;
    plan.splice(part, { from: at, to: at, text: `<c:barDir xmlns:c="${CHART}" val="${dir}"/>` });
  }
  const unplaced = (el: number): void => {
    const layout = under(t, el, ["layout", "manualLayout"]);
    if (layout !== undefined) plan.splice(part, { ...elementRange(t, layout), text: "" });
  };
  unplaced(area);
  for (const [k, { ax, text }] of axes.entries()) {
    if (ax === undefined) continue;
    const side = SIDES[run][k === 0 ? 0 : 1];
    setVal(plan, part, t, ax, "axPos", side);
    if (k === 0 && run === "bar") setWordsUp(plan, part, t, ax, ["txPr"], false);
    const title = text === undefined ? childNamed(t, ax, "title") : undefined;
    if (title === undefined) continue;
    unplaced(title);
    setWordsUp(plan, part, t, title, under(t, title, ["tx", "rich"]) === undefined ? ["txPr"] : ["tx", "rich"], side === "l");
  }
}

/** The axis titles, the value axis's format, the labels' place and the bars' way an edit sets. */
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
  const sideOf = (ax: number): string | undefined =>
    e.turn === undefined ? posOf(t, ax) : SIDES[e.turn][ax === across ? 0 : 1];
  const titled = (ax: number, text: string): string =>
    axisTitleXml(text, paint, 1000, sideOf(ax) === "l").replace(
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
  if (e.turn !== undefined) turnBars(plan, part, t, area, sets, e.turn);
  // Bars turned start where a new chart's do, unless the edit says the end.
  const first = e.firstAt ?? (e.turn === undefined ? undefined : e.turn === "bar" ? "top" : "bottom");
  if (across !== undefined && first !== undefined) setFirstAt(plan, part, t, [across, up], first);
}
