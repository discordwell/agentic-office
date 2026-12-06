// A chart as a deck's projection holds it: what it plots, its words, and whether its points are what its workbook
// holds. PieceView.chart carries it; deck-view/chart.ts prints it.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import { opt } from "../schemas.ts";

/** A chart's points and series past these are counted, not printed. */
export const CHART_POINTS = 12;
export const CHART_SERIES = 8;
/** A chart as a reader sees it: what it plots, its words, and whether its points are what its workbook holds. */
export interface ChartView {
  /** "clustered column"; several plots joined by " and ". */
  readonly type: string;
  readonly title: string | null;
  /** The axes it draws, each with its title. A pie has none. */
  readonly axes: readonly {
    readonly axis: "category" | "value" | "date" | "series";
    readonly title: string | null;
  }[];
  /** "bottom", "right"; null: no legend. */
  readonly legend: string | null;
  /** The first CHART_POINTS categories as drawn. */
  readonly categories: readonly string[];
  readonly categoryCount: number;
  /** The first CHART_SERIES series. */
  readonly series: readonly ChartSeriesView[];
  readonly moreSeries: number;
  /** Every series draws each point's value as its label; absent when not. */
  readonly labelled?: true;
  readonly data: ChartDataView;
  /** Why the tools cannot read this chart whole; null when they can. */
  readonly readOnly: string | null;
}
export interface ChartSeriesView {
  readonly name: string | null;
  /** The first CHART_POINTS values as the chart's number format draws them; "" for an empty point. */
  readonly values: readonly string[];
  readonly count: number;
  /** Data labels that hold text of their own, by point from 1. */
  readonly labels: readonly { readonly point: number; readonly text: string }[];
}
/** differs: each place the chart's points are not what its embedded workbook holds; empty when they agree. */
export type ChartDataView =
  | { readonly from: "embedded"; readonly differs: readonly string[] }
  | { readonly from: "linked"; readonly target: string }
  | { readonly from: "none" }
  | { readonly from: "unreadable"; readonly why: string };

const n = z.number().int().min(0);
export const ChartViewSchema: Schema<ChartView> = z.strictObject({
  type: z.string(),
  title: z.nullable(z.string()),
  axes: z.array(
    z.strictObject({
      axis: z.enum(["category", "value", "date", "series"]),
      title: z.nullable(z.string()),
    }),
  ),
  legend: z.nullable(z.string()),
  categories: z.array(z.string()),
  categoryCount: n,
  series: z.array(
    z.strictObject({
      name: z.nullable(z.string()),
      values: z.array(z.string()),
      count: n,
      labels: z.array(z.strictObject({ point: z.number().int().min(1), text: z.string() })),
    }),
  ),
  moreSeries: n,
  labelled: opt(z.literal(true)),
  data: z.discriminatedUnion("from", [
    z.strictObject({ from: z.literal("embedded"), differs: z.array(z.string()) }),
    z.strictObject({ from: z.literal("linked"), target: z.string() }),
    z.strictObject({ from: z.literal("none") }),
    z.strictObject({ from: z.literal("unreadable"), why: z.string() }),
  ]),
  readOnly: z.nullable(z.string()),
});
