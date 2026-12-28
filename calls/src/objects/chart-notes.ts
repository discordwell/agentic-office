// What a call says of a chart it gave other figures: what of its workbook and its labels does not say the same now.
import { allStay, figuresSource, formulasRead, pointsByX, standsFor } from "@agentic-office/service/core";
import type { Layout } from "../layout.ts";
import type { Told } from "../notes.ts";
import type { AskedChart } from "./chart-asked.ts";
import { chartsOn, type ChartAt } from "./charts.ts";
import type { PictureAt } from "./pictures.ts";

const cellsSaid = (cells: readonly string[]): string => (cells.length > 4 ? `${cells.slice(0, 3).join(", ")} and ${cells.length - 3} more cells` : cells.join(", "));

/** What became of the formulas in the cells a chart is read from, now that they hold the figures asked for. */
function formulasSaid(before: Layout, was: ChartAt, after: Layout, now: ChartAt): readonly { readonly code: string; readonly said: string }[] {
  const [had, has] = [formulasRead(before.doc, was.part, was.read), formulasRead(after.doc, now.part, now.read)];
  const gone = had.filter((c) => !has.includes(c));
  return [
    ...(gone.length === 0 ? [] : [{ code: "chart_formula_replaced", said: `${cellsSaid(gone)} of the chart's workbook held a formula that gave another number, and ${gone.length === 1 ? "holds" : "hold"} the new one now.` }]),
    ...(has.length === 0 ? [] : [{ code: "chart_formula_kept", said: `${cellsSaid(has)} of the chart's workbook ${has.length === 1 ? "holds a formula" : "hold formulas"}, left as the chart's number there is the same: "Edit Data" in Word counts it anew from the cells it names.` }]),
  ];
}

const named = (names: readonly string[]): string => names.map((n) => `"${n}"`).join(", ");

/** What a chart shows beside its figures that these left as it was, now that they are others or stand otherwise. */
function besideLeft(was: ChartAt, now: ChartAt): readonly { readonly code: string; readonly said: string }[] {
  const categories = standsFor(was.chart.categories, now.chart.categories, (c) => c);
  const ofSeries = standsFor(was.chart.series, now.chart.series, (s) => s.name);
  const [labels, cells, amounts, trends]: [string[], string[], string[], string[]] = [[], [], [], []];
  for (const [k, b] of now.chart.series.entries()) {
    const i = ofSeries[k] ?? -1;
    const [a, had, has] = [was.chart.series[i], was.beside[i], now.beside[k]];
    if (a === undefined || had === undefined || has === undefined) continue;
    const from = b.x === undefined ? categories : pointsByX(a, b);
    const others = from.length !== a.values.length || from.some((j, n) => j === null || a.values[j] !== b.values[n]);
    if (others || a.name !== b.name) labels.push(...has.typed.values(), ...has.fromCells.values());
    if (from.some((j, n) => b.values[n] !== null && (j === null ? has.fromCells.has(n) : a.values[j] !== null && had.fromCells.get(j) !== has.fromCells.get(n)))) cells.push(b.name);
    if (has.amounts && (others || !allStay(from, a.values.length))) amounts.push(b.name);
    if (b.x === undefined && has.trend && from.some((j, n) => j !== null && j !== n)) trends.push(b.name);
  }
  const more = labels.length > 3 ? ` and ${labels.length - 3} more` : "";
  const byPlace = [
    ...(cells.length === 0 ? [] : [`The labels of ${named(cells)} are taken from cells that ao does not move, and stand where they stood.`]),
    ...(amounts.length === 0 ? [] : [`The error bars of ${named(amounts)} have an amount for each place, and these are as they were.`]),
    ...(now.hidden.length === 0 || allStay(categories, was.chart.categories.length) ? [] : [`Word's filter hides ${named(now.hidden)}, whose figures stand by the places the categories had.`]),
    ...(trends.length === 0 ? [] : [`The trend line of ${named(trends)} runs through the points in their new order.`]),
  ];
  return [
    ...(labels.length === 0 ? [] : [{ code: "chart_labels_left", said: `The chart has labels that somebody typed, and they say what they said before: ${named(labels.slice(0, 3))}${more}. They are changed in Word.` }]),
    ...(byPlace.length === 0 ? [] : [{ code: "chart_by_place", said: byPlace.join(" ") }]),
  ];
}

/** Categories that were numbers or dates and are words now. */
function categoriesText({ read: { series: [was] } }: ChartAt, { read: { series: [now] } }: ChartAt): string | null {
  if (was?.categories.kind !== "number" || now?.categories.kind !== "text") return null;
  return `The categories were numbers in the format ${was.categories.formatCode ?? "General"}, and not every new one reads as one in it, so all are text now, on the page and in the workbook.`;
}

/** What Word finds behind a chart's figures when a person asks to edit them, where that is not what the page shows. */
function noWorkbook({ doc }: Layout, { part, read }: ChartAt): string | null {
  const src = figuresSource(doc, part, read);
  switch (src.kind) {
    case "embedded":
      return null;
    case "linked":
      return `The figures on the page are the new ones. They came from a workbook outside the file, ${src.target}, which still holds the old ones: "Refresh Data" in Word would bring those back.`;
    case "apart":
      return 'The figures on the page are the new ones. The chart does not say which cells of the workbook packed with it they are, so that stays as it was, and "Edit Data" in Word shows what it holds.';
    case "none":
      return 'The figures on the page are the new ones. The file has no workbook of them, so "Edit Data" in Word has none to open.';
  }
}

/** `p`: the chart's picture in the file given back. */
export function chartNotes(a: AskedChart, before: Layout, after: Layout, p: PictureAt, tracked: boolean): Told[] {
  const { line } = p.line;
  const chart = a.categories === undefined && a.series === undefined ? undefined : chartsOn(after).get(p.line)?.find((c) => c.picture.id === p.picture.id);
  const [left, text] = chart === undefined ? [null, null] : [noWorkbook(after, chart), categoriesText(a.of, chart)];
  return [
    ...(left === null ? [] : [{ code: "chart_no_workbook", line, said: left }]),
    ...(text === null ? [] : [{ code: "chart_categories_text", line, said: text }]),
    ...(chart === undefined ? [] : [...besideLeft(a.of, chart), ...formulasSaid(before, a.of, after, chart)].map((x) => ({ ...x, line }))),
    ...(tracked ? [{ code: "not_tracked", line, said: "Word tracks no change of a chart, so `reject` leaves this one as it is now." }] : []),
  ];
}
