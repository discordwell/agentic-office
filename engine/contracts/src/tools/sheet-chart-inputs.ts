// sheet.chart's wire shape: charts added, changed and deleted on one sheet, as the model sends them; the session
// parses them into ChartOps (session/sheet/parse-chart.ts).
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import type { ChartKind } from "@agentic-office/types";
import { opt } from "../schemas.ts";

export interface ChartSeriesInput {
  /** One row or one column: "C4:C9". */
  readonly values: string;
  /** The cell that names the series, "C3", or its text. */
  readonly name?: string | { readonly text: string };
}
/** Exactly one of add (a chart type), edit and delete (a chart's number as a read lists it). */
export interface ChartItem {
  readonly add?: ChartKind;
  readonly edit?: number;
  readonly delete?: number;
  /** edit and delete: the chart's title now, or "untitled". */
  readonly expect?: string;
  readonly title?: string | null;
  readonly categories?: string | null;
  readonly series?: readonly ChartSeriesInput[];
  /** add: the cells it covers, "J3:Q17", or its top-left cell; edit: the cells it moves to. */
  readonly at?: string;
  /** Axis titles: the categories' axis and the values' axis; null takes one off. */
  readonly axes?: { readonly categories?: string | null; readonly values?: string | null };
  /** The value axis's number format code, "$#,##0"; null shows the values' own format. */
  readonly numberFormat?: string | null;
  /** add: the categories the chart answers with, coloured, the rest grey (a bar or column chart). */
  readonly mark?: readonly string[];
  /** add: each point labelled with its value. */
  readonly labels?: boolean;
}
export interface SheetChartInput {
  readonly doc?: string;
  readonly base: number;
  readonly sheet: string;
  readonly charts: readonly ChartItem[];
  readonly note?: string;
}

const doc = opt(z.string().min(1));
const base = z.number().int().min(0);
const note = opt(z.string());
const chartSeries = z.strictObject({
  values: z.string().min(1),
  name: opt(z.union([z.string().min(1), z.strictObject({ text: z.string() })])),
});
export const ChartItemSchema: Schema<ChartItem> = z.strictObject({
  add: opt(z.enum(["column", "bar", "line", "pie", "area", "scatter"])),
  edit: opt(z.number().int().min(1)),
  delete: opt(z.number().int().min(1)),
  expect: opt(z.string()),
  title: opt(z.nullable(z.string())),
  categories: opt(z.nullable(z.string().min(1))),
  series: opt(z.array(chartSeries).min(1).max(20)),
  at: opt(z.string().min(1)),
  axes: opt(
    z.strictObject({
      categories: opt(z.nullable(z.string().min(1))),
      values: opt(z.nullable(z.string().min(1))),
    }),
  ),
  numberFormat: opt(z.nullable(z.string().min(1))),
  mark: opt(z.array(z.string().min(1)).min(1).max(50)),
  labels: opt(z.boolean()),
});
export const SheetChartInputSchema: Schema<SheetChartInput> = z.strictObject({
  doc,
  base,
  sheet: z.string().min(1),
  charts: z.array(ChartItemSchema).min(1).max(20),
  note,
});
