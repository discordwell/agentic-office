// A DrawingML chart part as a reader sees it (ECMA-376 Part 1), for a chart in a deck or on a worksheet: its plots,
// title, axes, legend and series, each series with its name, categories and values as the part's caches hold them
// and the cell references they were read from. Every element keeps its token, so a writer splices in place.
import type { ChartStack } from "@agentic-office/types";

/** A text the chart draws: rich text runs, a cell's cached text, or a typed value. */
export interface ChartText {
  readonly text: string;
  readonly from: "rich" | "cell" | "typed";
  /** The formula text of the cell it was read from, "Sheet1!$B$1"; null when not from a cell. */
  readonly ref: string | null;
  /** The c:tx element that holds it. */
  readonly el: number;
}

/** A series' categories or values: the cached points by index, and the cells they were read from. */
export interface ChartPoints {
  /** The c:f text, "Sheet1!$B$2:$B$5"; null for typed points or none. */
  readonly ref: string | null;
  readonly kind: "text" | "number" | "multi" | "none";
  /** c:strLit or c:numLit: typed in the part, with no cells behind them. */
  readonly literal: boolean;
  readonly formatCode: string | null;
  /** c:ptCount: the points the series has, drawn or empty. */
  readonly count: number;
  /** Index i is point i; null where the cache holds none. */
  readonly points: readonly (string | number | null)[];
  /** The c:cat, c:val, c:xVal or c:yVal element; null when the series has none. */
  readonly el: number | null;
}

export interface ChartLabel {
  /** c:idx of the data label: the point, from 0. */
  readonly point: number;
  readonly text: ChartText;
}

export interface ChartSeries {
  /** Index into ChartRead.plots. */
  readonly plot: number;
  readonly el: number;
  readonly name: ChartText | null;
  readonly categories: ChartPoints;
  readonly values: ChartPoints;
  /** A bubble chart's sizes; absent for any other series. */
  readonly sizes?: ChartPoints;
  /** Data labels whose text is fixed, not a value the chart draws. */
  readonly labels: readonly ChartLabel[];
  /** Each point's value drawn as its label: c:showVal on the series' c:dLbls, else its plot's. */
  readonly showsValues: boolean;
}

export interface ChartAxis {
  readonly kind: "category" | "value" | "date" | "series";
  readonly el: number;
  readonly title: ChartText | null;
  readonly deleted: boolean;
  /** Its c:numFmt: the code, and whether it shows its source's format instead; null when it has none. */
  readonly format: { readonly code: string; readonly linked: boolean } | null;
  /** c:scaling's c:min and c:max; null where the application sets that end. */
  readonly min: number | null;
  readonly max: number | null;
}

export interface ChartPlot {
  /** "barChart", "lineChart". */
  readonly local: string;
  readonly el: number;
  /** As a person names it: "clustered column", "line", "pie". */
  readonly words: string;
  /** Its c:grouping where it stacks its series; null where they stand side by side, or it has none. */
  readonly stack: ChartStack | null;
}

export interface ChartRead {
  /** A chartex part (cx:chartSpace): Office 2016's waterfall, treemap and the like, read for its summary only. */
  readonly ex: boolean;
  readonly plots: readonly ChartPlot[];
  readonly title: ChartText | null;
  readonly titleDeleted: boolean;
  readonly axes: readonly ChartAxis[];
  /** c:legendPos's value, "b" when it states none; null when the chart has no legend. */
  readonly legend: string | null;
  readonly series: readonly ChartSeries[];
  /** c:externalData's relationship id: the chart's own workbook, embedded or linked. */
  readonly data: string | null;
  /** c:autoUpdate: the application reloads a linked workbook's values when the file opens. */
  readonly autoUpdate: boolean;
  readonly date1904: boolean;
}
