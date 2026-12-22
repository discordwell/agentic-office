// The charts of a workbook as a person sees them: one that draws nothing, or a series that does; one whose axes, title and
// legend Excel draws otherwise than meant; one drawn over filled cells, a note or another chart. Of a file as it was,
// only what the change brought (chart-faults.ts).
import type { OpenDocument } from "@agentic-office/contracts";
import { cut, listed, type BookRead, type Finding } from "@agentic-office/service/ao/check";
import { readChart, unsaidIn, type ChartRead } from "@agentic-office/service/core/charts";
import { partXml } from "@agentic-office/service/core/opc";
import { coveredBy, drawnOver, type Drawn, type Span } from "@agentic-office/service/core/sheet-ops";
import type { CellModel, ChartModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { formatA1, parseA1, type Area } from "@agentic-office/types";
import { brought, type ChartFault } from "./chart-faults.ts";
import { drawsNothing } from "./chart-cells.ts";
import { takenAsOn, unsaidSaid } from "./chart-unsaid.ts";

type Said = Pick<ChartFault, "what" | "seen" | "fix" | "rank"> & { readonly reach?: number };

/** A cell of the sheet that shows something: an empty text a formula gives does not, nor what a hidden row holds. */
const shows = (sheet: SheetModel) => (c: CellModel): boolean =>
  c.input.kind !== "empty" && !(c.cached?.kind === "text" && c.cached.s === "") && sheet.rows.get(c.at.row)?.hidden !== true && sheet.cols.get(c.at.col)?.hidden !== true;

/** Two frames cover each other where they share this much of the smaller one's width and height: less is a margin. */
const SHARED = 0.1;
/** The share of a text box a chart drawn over it hides, for its words to be hidden. */
const HIDDEN = 0.5;

/** An area's first cell. */
const cellOf = (a: Area): string => formatA1({ top: a.top, bottom: a.top, left: a.left, right: a.left }, null);
const shared = (a: Span, b: Span): number => Math.max(0, Math.min(a.to, b.to) - Math.max(a.from, b.from)) / Math.min(a.to - a.from, b.to - b.from);
const meet = (a: Drawn, b: Drawn, share: number): boolean => shared(a.x, b.x) >= share && shared(a.y, b.y) >= share;

/** The first cell of a place for the chart beside all else on the sheet, in the rows it stands in. */
function clearCell(sheet: SheetModel, d: Drawn, drawn: readonly Drawn[]): string {
  const right = Math.max(sheet.used?.right ?? 0, ...drawn.filter((o) => o !== d).map((o) => o.over.right));
  return cellOf({ ...d.over, left: right + 2 });
}

/** Whether a series' values are read from cells of this sheet under the frame. */
function ownCells(sheet: SheetModel, values: string | null, over: Area): boolean {
  const p = values === null ? null : parseA1(values);
  if (p?.ok !== true || p.sheet?.toLowerCase() !== sheet.name.toLowerCase()) return false;
  const r = p.range;
  return r.top <= over.bottom && over.top <= r.bottom && r.left <= over.right && over.left <= r.right;
}

/** What the chart `d` of the sheet lies over; null for nothing. */
function lyingOver(sheet: SheetModel, d: Drawn, drawn: readonly Drawn[]): Said | null {
  const { cells } = coveredBy(sheet, d.over, d.chart?.n ?? null, shows(sheet));
  const later = drawn.indexOf(d);
  const charts = drawn.flatMap((o, i) => (o.chart !== null && i < later && meet(o, d, SHARED) ? [o.chart] : []));
  const notes = drawn.flatMap((o, i) => (o.words !== "" && i < later && meet(o, d, HIDDEN) ? [o.words] : []));
  const own = cells !== null && (d.chart?.series ?? []).some((x) => ownCells(sheet, x.values, d.over));
  const what = [
    ...charts.map((c) => `chart ${c.n}${c.title === null ? "" : ` "${cut(c.title)}"`}`),
    ...notes.map((w) => `the text box "${cut(w)}"`),
    ...(cells === null ? [] : [`${cells.count} filled ${cells.count === 1 ? "cell" : "cells"} in ${cells.at}${own ? ", its own figures among them" : ""}`]),
  ];
  if (what.length === 0) return null;
  return { what: "over", seen: `it is drawn over ${listed(what)}`, fix: `Move it clear of them: at ${clearCell(sheet, d, drawn)} nothing stands`, rank: 1, reach: (cells?.count ?? 0) + charts.length + notes.length };
}

const tokensOf = (doc: OpenDocument, c: ChartModel): { readonly read: ChartRead; readonly t: Parameters<typeof readChart>[0] } | null => {
  const part = partXml(doc, c.part);
  if (part?.ok !== true) return null;
  const read = readChart(part.xml.tokens);
  return read.ex || read.plots.length === 0 ? null : { read, t: part.xml.tokens };
};

function faultsOn(doc: OpenDocument, model: WorkbookModel, sheet: SheetModel): ChartFault[] {
  const by = takenAsOn(doc);
  const drawn = drawnOver(doc, sheet);
  return sheet.charts.flatMap((c) => {
    const x = tokensOf(doc, c);
    const d = drawn.find((o) => o.chart === c);
    const unsaid = x === null || by === null ? null : unsaidSaid(unsaidIn(x.t, x.read), by, "Excel");
    const said: (Said | null)[] = [
      x === null ? null : drawsNothing(x.t, x.read, model),
      d === undefined ? null : lyingOver(sheet, d, drawn),
      unsaid === null ? null : { ...unsaid, what: "unsaid", rank: 1 },
    ];
    const cells = c.series.map((s) => s.values ?? "").join(" ");
    const cell = d === undefined ? "" : ` at ${cellOf(d.over)}`;
    const at = `sheet "${sheet.name}", chart ${c.n}${c.title === null ? cell : ` "${cut(c.title)}"`}`;
    const signs = [...(c.title === null ? [] : [`${sheet.name} ${c.title}`]), `cells ${cells}`];
    return said.flatMap((s) => (s === null ? [] : [{ reach: 1, ...s, at, signs }]));
  });
}

const faultsIn = ({ doc, model }: BookRead): ChartFault[] => model.sheets.flatMap((s) => (s.state === "visible" ? faultsOn(doc, model, s) : []));

/** What is wrong with the charts of a workbook, less what stood in it as it was; `was`: null where that is not known. */
export const bookCharts = (was: BookRead | null, now: BookRead): Finding[] => brought(was === null ? [] : faultsIn(was), faultsIn(now));
