// The charts of a workbook as a person sees them: one that draws nothing, or a series that does; one whose axes, title and
// legend Excel draws otherwise than meant; one drawn over filled cells, a text that runs on, a note or another chart. Of a
// file as it was, only what the change brought (chart-faults.ts).
import type { OpenDocument } from "@agentic-office/contracts";
import { cut, listed, type BookRead } from "../check/index.ts";
import { leavesHidden, readChart, unsaidIn, type ChartRead } from "../../core/charts/index.ts";
import { partXml } from "../../core/opc/index.ts";
import { columnPoints, printEstimate } from "../../core/printing/index.ts";
import { coveredBy, drawnOver, type Drawn, type Span } from "../../core/sheet-ops/index.ts";
import type { CellModel, ChartModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import type { XmlTokens } from "../../core/xml/index.ts";
import { formatA1, parseA1, type Area } from "@agentic-office/types";
import { modelOf } from "../../folder/xlsx/index.ts";
import { namesUnderBars } from "./chart-axis-names.ts";
import { cutOff } from "./chart-ends.ts";
import { type ChartFault } from "./chart-faults.ts";
import { labelsOver } from "./chart-labels.ts";
import { unlikeCells } from "./chart-stored.ts";
import { labelsUnsaid, legendOver, takenAsOn, unsaidSaid } from "./chart-unsaid.ts";
import { DRAWS_NOTHING, drawsNothing, SERIES_NOTHING } from "./chart-cells.ts";
import { asCells } from "./chart-as-cells.ts";
import { readsHeading } from "./chart-heading.ts";
import { textsUnder } from "./chart-over-text.ts";

type Said = Pick<ChartFault, "what" | "seen" | "fix" | "rank"> & { readonly reach?: number };

/** A cell of the sheet that shows something: an empty text a formula gives does not, nor what a hidden row holds. */
const shows = (sheet: SheetModel) => (c: CellModel): boolean =>
  c.input.kind !== "empty" && !(c.cached?.kind === "text" && c.cached.s === "") && sheet.rows.get(c.at.row)?.hidden !== true && sheet.cols.get(c.at.col)?.hidden !== true;

/** Two frames cover each other where they share this much of the smaller one's width and height: less is a margin. */
const SHARED = 0.1;
/** The share of a text box a chart drawn over it hides, for its words to be hidden. */
const HIDDEN = 0.5;

/** An area's first cell. */
export const cellOf = (a: Area): string => formatA1({ top: a.top, bottom: a.top, left: a.left, right: a.left }, null);
const shared = (a: Span, b: Span): number => Math.max(0, Math.min(a.to, b.to) - Math.max(a.from, b.from)) / Math.min(a.to - a.from, b.to - b.from);
const meet = (a: Drawn, b: Drawn, share: number): boolean => shared(a.x, b.x) >= share && shared(a.y, b.y) >= share;

/** A place this many rows under where a chart stands is still found by who looks for it. */
const NEAR = 40;

/**
 * The first cell of a free place for the chart: beside all else on the sheet, in the rows it stands in, or in its own
 * columns under all else, where a text there would run on under it or the sheet would print more pages across.
 */
function clearCell(model: WorkbookModel, sheet: SheetModel, d: Drawn, drawn: readonly Drawn[]): string {
  const others = drawn.filter((o) => o !== d);
  const left = Math.max(sheet.used?.right ?? 0, ...others.map((o) => o.over.right)) + 2;
  const top = Math.max(sheet.used?.bottom ?? 0, ...others.map((o) => o.over.bottom)) + 2;
  const beside = { ...d.over, left, right: left + d.over.right - d.over.left };
  const from = Array.from({ length: left - 1 }, (_, i) => columnPoints(sheet, i + 1)).reduce((x, y) => x + y, 0);
  const metThere = textsUnder(model, sheet, { ...d, over: beside, x: { from, to: from + d.x.to - d.x.from } }) !== null;
  const across = (charts: SheetModel["charts"]): number => printEstimate(model, { ...sheet, charts }).across.length;
  const wider = (): boolean => across(sheet.charts.map((c) => (c === d.chart && c.at !== null ? { ...c, at: { ...c.at, left, right: left + c.at.right - c.at.left } } : c))) > across(sheet.charts);
  return cellOf(metThere || (top - d.over.bottom <= NEAR && wider()) ? { ...d.over, top } : beside);
}

/** Whether a series' values are read from cells of this sheet under the frame. */
function ownCells(sheet: SheetModel, values: string | null, over: Area): boolean {
  const p = values === null ? null : parseA1(values);
  if (p?.ok !== true || p.sheet?.toLowerCase() !== sheet.name.toLowerCase()) return false;
  const r = p.range;
  return r.top <= over.bottom && over.top <= r.bottom && r.left <= over.right && over.left <= r.right;
}

/** What the chart `d` of the sheet lies over; null for nothing. */
function lyingOver(model: WorkbookModel, sheet: SheetModel, d: Drawn, drawn: readonly Drawn[]): Said | null {
  const { cells } = coveredBy(sheet, d.over, d.chart?.n ?? null, shows(sheet));
  const later = drawn.indexOf(d);
  const charts = drawn.flatMap((o, i) => (o.chart !== null && i < later && meet(o, d, SHARED) ? [o.chart] : []));
  const notes = drawn.flatMap((o, i) => (o.words !== "" && i < later && meet(o, d, HIDDEN) ? [o.words] : []));
  const own = cells !== null && (d.chart?.series ?? []).some((x) => ownCells(sheet, x.values, d.over));
  const what = [
    ...charts.map((c) => `chart ${c.n}${c.title === null || c.title === "" ? "" : ` "${cut(c.title)}"`}`),
    ...notes.map((w) => `the text box "${cut(w)}"`),
    ...(cells === null ? [] : [`${cells.count} filled ${cells.count === 1 ? "cell" : "cells"} in ${cells.at}${own ? ", its own figures among them" : ""}`]),
  ];
  if (what.length === 0) return null;
  return { what: "over", seen: `it is drawn over ${listed(what)}`, fix: `Move it clear of them: at ${clearCell(model, sheet, d, drawn)} nothing stands`, rank: 1, reach: (cells?.count ?? 0) + charts.length + notes.length };
}

/** The charts of a sheet that lie over its filled cells, a text box or another chart, or over a text that runs on under them. */
export function chartsOverWords({ doc, model }: BookRead, sheet: SheetModel): (Pick<ChartFault, "at" | "what" | "seen" | "fix"> & { readonly chart: ChartModel })[] {
  const drawn = drawnOver(doc, sheet);
  return drawn.flatMap((d) => {
    const { chart } = d;
    return chart === null ? [] : [lyingOver(model, sheet, d, drawn), textsUnder(model, sheet, d)].flatMap((s) => (s === null ? [] : [{ ...s, chart, at: chartAt(sheet, chart, d.over) }]));
  });
}

/** Figures stored in the chart's part that its cells have otherwise now: Excel draws the cells, a preview what is stored. */
function storedOld(t: XmlTokens, read: ChartRead, model: WorkbookModel): Said | null {
  const all = unlikeCells(t, read, model).filter((u) => u.what === "value");
  const [first] = all;
  if (first === undefined) return null;
  const more = all.length === 1 ? "" : `, and ${all.length - 1} more`;
  return { what: "stored", seen: `it stores ${first.shown} where ${first.at} holds ${first.holds}${more}: Excel draws the cells, a preview or a phone what is stored`, fix: "Run ao check on it with --values, which stores what the cells hold", rank: 3, reach: all.length };
}

/** A chart's part as it is stored, `read`, and as Excel draws it from its cells, `drawn`. */
function partOf(doc: OpenDocument, model: WorkbookModel, c: ChartModel): { readonly t: XmlTokens; readonly read: ChartRead; readonly drawn: ChartRead } | null {
  const part = partXml(doc, c.part);
  if (part?.ok !== true) return null;
  const t = part.xml.tokens;
  const read = readChart(t);
  return read.ex || read.plots.length === 0 ? null : { t, read, drawn: asCells(read, model, leavesHidden(t)) };
}

/** Which chart of the workbook a line speaks of: its number and its title, or where it stands. */
const chartAt = (sheet: SheetModel, c: ChartModel, over: Area | undefined): string =>
  `sheet "${sheet.name}", chart ${c.n}${c.title !== null && c.title !== "" ? ` "${cut(c.title)}"` : over === undefined ? "" : ` at ${cellOf(over)}`}`;

function faultsOn(doc: OpenDocument, model: WorkbookModel, sheet: SheetModel): ChartFault[] {
  const on = takenAsOn(doc);
  const drawn = drawnOver(doc, sheet);
  return sheet.charts.flatMap((c) => {
    const x = partOf(doc, model, c);
    const d = drawn.find((o) => o.chart === c);
    const frame = d === undefined ? null : { w: d.x.to - d.x.from, h: d.y.to - d.y.from };
    const none = x === null ? null : drawsNothing(x.t, x.read, model);
    const said: (Said | null)[] = [
      none,
      x === null || none !== null ? null : readsHeading(x.read, model),
      d === undefined ? null : lyingOver(model, sheet, d, drawn),
      d === undefined ? null : textsUnder(model, sheet, d),
      x === null ? null : legendOver(unsaidIn(x.t, x.read), "openpyxl: `legend.overlay = False`"),
      x === null || !on ? null : unsaidSaid(unsaidIn(x.t, x.read), frame),
      x === null ? null : labelsUnsaid(unsaidIn(x.t, x.read), doc),
      x === null || frame === null ? null : labelsOver(x.t, x.drawn, frame),
      x === null || none !== null ? null : namesUnderBars(x.t, x.drawn, 'openpyxl: `chart.x_axis.tickLblPos = "low"`'),
      x === null || none !== null ? null : storedOld(x.t, x.read, model),
      ...(x === null ? [] : cutOff(x.t, x.drawn)),
    ];
    const cells = c.series.map((s) => s.values ?? "").join(" ");
    const at = chartAt(sheet, c, d?.over);
    const signs = [...(c.title === null ? [] : [`${sheet.name} ${c.title}`]), `cells ${cells}`];
    return said.flatMap((s) => (s === null ? [] : [{ reach: 1, ...s, at, signs }]));
  });
}

const faultsIn = ({ doc, model }: BookRead): ChartFault[] => model.sheets.flatMap((s) => (s.state === "visible" ? faultsOn(doc, model, s) : []));

/** The charts a drawing of a workbook shows empty, or short of a series, a line each with the reason. */
export function emptyCharts(bytes: Uint8Array): string[] {
  const now = modelOf(bytes);
  const all = typeof now === "string" ? [] : faultsIn(now);
  return all.filter((f) => f.what === DRAWS_NOTHING || f.what === SERIES_NOTHING).map((f) => `${f.at}: ${f.seen}. ${f.fix}.`);
}
