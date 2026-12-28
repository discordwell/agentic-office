// The charts of a file's lines: each a picture of its line (pictures.ts), with what its part draws.
import { besideOf, chartPartOf, chartShown, figuresKept, frameOf, hiddenNames, partXml, readChart, viewOf, type Beside, type ChartRead } from "@agentic-office/service/core";
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import type { NamedChart } from "../chart-trim.ts";
import { openedFile } from "../file.ts";
import type { Laid, Layout } from "../layout.ts";
import { linesOf } from "../session.ts";
import { picturesOn, type PictureAt } from "./pictures.ts";
import type { Chart } from "./types.ts";

export interface ChartAt extends PictureAt {
  readonly part: PartName;
  readonly read: ChartRead;
  /** What stands beside each series' figures, and the names of the series that a filter hides. */
  readonly beside: readonly Beside[];
  readonly hidden: readonly string[];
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
    const beside = read.series.map((s) => besideOf(tokens, s));
    return [{ ...p, part, read, beside, hidden: hiddenNames(tokens), chart: { id: p.picture.id, title, kind, categories, series, readOnly: figuresKept(doc, part, tokens, read) } }];
  };
  const on = new Map([...picturesOn(layout)].map(([l, of]) => [l, of.flatMap(chartOf)] as const).filter(([, of]) => of.length > 0));
  FOUND.set(layout, on);
  return on;
}

/** The charts of a Word file by the names that edits give them; null for one that does not open. */
export async function chartsInWord(file: Uint8Array): Promise<{ readonly doc: OpenDocument; readonly charts: readonly NamedChart[] } | null> {
  const opened = await openedFile(file);
  if (!opened.ok) return null;
  const layout = await linesOf(opened.file);
  return { doc: layout.doc, charts: [...chartsOn(layout)].flatMap(([l, of]) => of.map((c) => ({ id: c.chart.id, line: l.line, part: c.part }))) };
}
