// Which charts' figures can be written, and why the others stay as they are.
import type { ChartKeptWhy, OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import type { XmlTokens } from "../xml/tokenize.ts";
import { placesOf } from "./combine.ts";
import { chartSource, openEmbedded } from "./data.ts";
import { blockOf } from "./layout.ts";
import type { ChartRead } from "./model.ts";

/** The plots whose data deck.chart writes: one series of points per category. */
const DATA_PLOTS = new Set([
  "barChart",
  "bar3DChart",
  "lineChart",
  "line3DChart",
  "pieChart",
  "pie3DChart",
  "doughnutChart",
  "areaChart",
  "area3DChart",
  "radarChart",
]);

export const reloaded = (target: string): string => `its data is linked to ${target}, which PowerPoint reloads`;
export const unopened = (why: string): string => `its workbook: ${why}`;

/** Why the figures of a chart of its kind stay; null for one whose are written. */
export function kindFixed(t: XmlTokens, read: ChartRead): { readonly why: ChartKeptWhy; readonly detail: string } | null {
  const plot = read.plots[0];
  if (read.plots.length > 1 && placesOf(t, read) === null) return { why: "plots", detail: `it combines ${read.plots.length} chart types` };
  return plot === undefined || !DATA_PLOTS.has(plot.local) ? { why: "kind", detail: `it is a ${plot?.words ?? "chart"} chart` } : null;
}

/** Why a chart's figures stay as they are, whatever is asked of them; null where they can be written. */
export function figuresFixed(doc: OpenDocument, part: PartName, t: XmlTokens, read: ChartRead): string | null {
  const kind = kindFixed(t, read);
  if (kind !== null) return kind.detail;
  const src = chartSource(doc, part, read);
  if (src.kind === "linked" && read.autoUpdate) return reloaded(src.target);
  if (src.kind !== "embedded") return null;
  const block = blockOf(read);
  if (typeof block === "string") return block;
  const book = openEmbedded(doc, src.part);
  return typeof book === "string" ? unopened(book) : null;
}
