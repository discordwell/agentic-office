// The schemas of a deck's chart ops, whose types are DeckChartOp in
// @agentic-office/types: a chart's data, a new chart, a chart's look, and a new chart in a new slide's fill.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import type { ChartFill, DeckChartOp } from "@agentic-office/types";
import { AnchorIdSchema, opt } from "../schemas.ts";
import {
  CHART_LEGENDS,
  CHART_SIZE_PARTS,
  CHART_TICK_LABELS,
  ChartDressSchema,
  NamedLabelsSchema,
  SeriesPlaceSchema,
} from "../tools/deck-chart-inputs.ts";
import { BoxSchema } from "./model-values.ts";

type ChartData = Extract<DeckChartOp, { op: "chart_data" }>;
type AddChart = Extract<DeckChartOp, { op: "add_chart" }>;
type ChartLook = Extract<DeckChartOp, { op: "chart_look" }>;

const seriesIn = z.strictObject({
  name: z.string().min(1),
  values: z.array(z.nullable(z.number())),
  format: opt(z.string().min(1)),
});
/** `kept` and `keptOf` as DeckChartSeriesAgain says them: which points keep their number, and of which series. */
const seriesAgain = seriesIn.extend({
  kept: opt(z.array(z.nullable(z.number().int().min(0)))),
  keptOf: opt(z.number().int().min(0)),
});
export const chartFill: Schema<ChartFill> = z.strictObject({
  chart: z.enum(["bar", "column", "line", "pie"]),
  title: opt(z.string()),
  categories: z.array(z.string()),
  series: z.array(seriesIn),
  numberFormat: opt(z.string().min(1)),
  stack: opt(z.enum(["stacked", "percent"])),
  seriesPlaces: opt(z.array(SeriesPlaceSchema)),
  axes: opt(z.literal(true)),
  alt: opt(z.string()),
});
export const ChartDataSchema: Schema<ChartData> = z.strictObject({
  op: z.literal("chart_data"),
  anchor: AnchorIdSchema,
  expect: z.string(),
  categories: opt(z.array(z.string())),
  series: z.array(seriesAgain),
  remove: z.array(z.string()),
  inPlace: opt(z.literal(true)),
  colours: opt(z.enum(["position", "series"])),
  order: opt(z.array(z.string())),
  after: opt(z.array(z.union([z.number().int().min(0), z.string()]))),
  numberFormat: opt(z.string().min(1)),
});
export const AddChartSchema: Schema<AddChart> = z.strictObject({
  op: z.literal("add_chart"),
  kind: z.enum(["bar", "column", "line", "pie", "scatter"]),
  slide: AnchorIdSchema,
  into: z.nullable(z.string()),
  box: z.nullable(BoxSchema),
  title: z.nullable(z.string()),
  categories: z.array(z.string()),
  series: z.array(seriesIn),
  alt: z.nullable(z.string()),
  numberFormat: z.nullable(z.string().min(1)),
  stack: opt(z.enum(["stacked", "percent"])),
  places: opt(z.array(SeriesPlaceSchema)),
  axes: opt(z.literal(true)),
});
export const ChartLookSchema: Schema<ChartLook> = z.strictObject({
  op: z.literal("chart_look"),
  anchor: AnchorIdSchema,
  expect: z.string(),
  sizes: z.array(z.strictObject({ part: z.enum(CHART_SIZE_PARTS), pt: z.number() })),
  colours: z.array(z.strictObject({ series: z.string(), colour: z.string() })),
  places: opt(z.array(SeriesPlaceSchema)),
  axis: opt(z.strictObject({ min: z.nullable(z.number()), max: z.nullable(z.number()) })),
  stack: opt(z.nullable(z.enum(["stacked", "percent"]))),
  legend: opt(z.nullable(z.enum(CHART_LEGENDS))),
  tickLabels: opt(z.enum(CHART_TICK_LABELS)),
  dress: opt(ChartDressSchema),
  labels: opt(z.array(NamedLabelsSchema)),
  ink: opt(z.string()),
});
