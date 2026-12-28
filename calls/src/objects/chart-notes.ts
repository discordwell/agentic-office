// What a call says of a chart it gave other figures: what of its workbook and its labels does not say the same now.
import { figuresSource, formulasRead } from "@agentic-office/service/core";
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

/** The typed labels of the series that have other values now, which still say what they said. */
function labelsLeft(was: ChartAt, now: ChartAt): string | null {
  const old = new Set(was.chart.series.map((s) => JSON.stringify([s.name, s.values])));
  const left = now.chart.series.flatMap((s, k) => (old.has(JSON.stringify([s.name, s.values])) ? [] : (now.labels[k] ?? [])));
  if (left.length === 0) return null;
  const more = left.length > 3 ? ` and ${left.length - 3} more` : "";
  return `The chart has labels that somebody typed, and they say what they said before: ${left.slice(0, 3).map((x) => `"${x}"`).join(", ")}${more}. They are changed in Word.`;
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
  const [left, labels] = chart === undefined ? [null, null] : [noWorkbook(after, chart), labelsLeft(a.of, chart)];
  return [
    ...(left === null ? [] : [{ code: "chart_no_workbook", line, said: left }]),
    ...(labels === null ? [] : [{ code: "chart_labels_left", line, said: labels }]),
    ...(chart === undefined ? [] : formulasSaid(before, a.of, after, chart).map((x) => ({ ...x, line }))),
    ...(tracked ? [{ code: "not_tracked", line, said: "Word tracks no change of a chart, so `reject` leaves this one as it is now." }] : []),
  ];
}
