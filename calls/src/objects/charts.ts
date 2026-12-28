// The charts of a file's lines: each a picture of its line (pictures.ts), with what its part draws.
import { chartPartOf, chartShown, figuresKept, figuresSource, formulasRead, frameOf, partXml, readChart, typedLabels, viewOf, type ChartRead } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import type { Laid, Layout } from "../layout.ts";
import { picturesOn, type PictureAt } from "./pictures.ts";
import type { Chart } from "./types.ts";

export interface ChartAt extends PictureAt {
  readonly part: PartName;
  readonly read: ChartRead;
  /** The labels that somebody typed, by series. */
  readonly labels: readonly (readonly string[])[];
  readonly chart: Chart;
}

const FOUND = new WeakMap<Layout, ReadonlyMap<Laid, readonly ChartAt[]>>();

/** The charts of each line that shows one. */
export function chartsOn(layout: Layout): ReadonlyMap<Laid, readonly ChartAt[]> {
  const had = FOUND.get(layout);
  if (had !== undefined) return had;
  const { doc } = layout;
  const stories = new Map(viewOf(doc).wdoc.stories.map((s) => [s.scope, s] as const));
  const chartOf = (p: PictureAt): ChartAt[] => {
    const story = p.picture.kind === "chart" ? stories.get(p.line.scope) : undefined;
    const frame = story === undefined ? null : frameOf(story.named, p.el);
    const part = story === undefined || frame === null ? null : chartPartOf(doc, story.part, story.named, frame);
    const xml = part === null ? undefined : partXml(doc, part);
    if (part === null || xml?.ok !== true) return [];
    const { tokens } = xml.xml;
    const read = readChart(tokens);
    const { title, kind, categories, series } = chartShown(tokens, read);
    const labels = read.series.map((s) => typedLabels(tokens, s));
    return [{ ...p, part, read, labels, chart: { id: p.picture.id, title, kind, categories, series, readOnly: figuresKept(doc, part, tokens, read) } }];
  };
  const on = new Map([...picturesOn(layout)].map(([l, of]) => [l, of.flatMap(chartOf)] as const).filter(([, of]) => of.length > 0));
  FOUND.set(layout, on);
  return on;
}

const cellsSaid = (cells: readonly string[]): string => (cells.length > 4 ? `${cells.slice(0, 3).join(", ")} and ${cells.length - 3} more cells` : cells.join(", "));

/** What became of the formulas in the cells a chart is read from, now that they hold the figures asked for. */
export function formulasSaid(before: Layout, was: ChartAt, after: Layout, now: ChartAt): readonly { readonly code: string; readonly said: string }[] {
  const [had, has] = [formulasRead(before.doc, was.part, was.read), formulasRead(after.doc, now.part, now.read)];
  const gone = had.filter((c) => !has.includes(c));
  return [
    ...(gone.length === 0 ? [] : [{ code: "chart_formula_replaced", said: `${cellsSaid(gone)} of the chart's workbook held a formula that gave another number, and ${gone.length === 1 ? "holds" : "hold"} the new one now.` }]),
    ...(has.length === 0 ? [] : [{ code: "chart_formula_kept", said: `${cellsSaid(has)} of the chart's workbook ${has.length === 1 ? "holds a formula" : "hold formulas"}, left as the chart's number there is the same: "Edit Data" in Word counts it anew from the cells it names.` }]),
  ];
}

/** The typed labels of the series that have other values now, which still say what they said. */
export function labelsLeft(was: ChartAt, now: ChartAt): string | null {
  const old = new Set(was.chart.series.map((s) => JSON.stringify([s.name, s.values])));
  const left = now.chart.series.flatMap((s, k) => (old.has(JSON.stringify([s.name, s.values])) ? [] : (now.labels[k] ?? [])));
  if (left.length === 0) return null;
  const more = left.length > 3 ? ` and ${left.length - 3} more` : "";
  return `The chart has labels that somebody typed, and they say what they said before: ${left.slice(0, 3).map((x) => `"${x}"`).join(", ")}${more}. They are changed in Word.`;
}

/** What Word finds behind a chart's figures when a person asks to edit them, where that is not what the page shows. */
export function noWorkbook({ doc }: Layout, { part, read }: ChartAt): string | null {
  const src = figuresSource(doc, part, read);
  switch (src.kind) {
    case "embedded":
      return null;
    case "linked":
      return `The figures on the page are the new ones. They came from a workbook outside the file, ${src.target}, which still holds the old ones: "Update Link" in Word would bring those back.`;
    case "apart":
      return 'The figures on the page are the new ones. The chart does not say which cells of the workbook packed with it they are, so that stays as it was, and "Edit Data" in Word shows what it holds.';
    case "none":
      return 'The figures on the page are the new ones. The file has no workbook of them, so "Edit Data" in Word has none to open.';
  }
}
