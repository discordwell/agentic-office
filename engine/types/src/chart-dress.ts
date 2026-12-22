// What a chart is given beside its data, in a workbook and on a slide alike, each as a person switches it on or off in
// Office: its title, its axes' titles, its gridlines, where its value axes start and end, and the values at its points.
// Each undefined stays as the chart has it, or as a new chart is drawn.
import type { ChartFirstAt } from "./sheet.ts";

/** Which axes' gridlines a chart draws: across the values, across the categories, both or none. */
export type ChartGridlines = "none" | "values" | "categories" | "both";

/** Where a value axis starts and ends; null for an end the application sets. */
export interface AxisEnds {
  readonly min: number | null;
  readonly max: number | null;
}

/** The axes a chart may title: the one across, the value axis, and the second value axis at the right. */
export interface AxisTitles {
  readonly category?: string | null;
  readonly value?: string | null;
  readonly second?: string | null;
}

export interface ChartDress {
  /** Null takes it off, the one an application makes of a lone series' name too. */
  readonly title?: string | null;
  readonly axisTitles?: AxisTitles;
  readonly gridlines?: ChartGridlines;
  readonly ends?: AxisEnds;
  readonly secondEnds?: AxisEnds;
  /** The end a bar chart draws its first category's bar at. */
  readonly firstAt?: ChartFirstAt;
}

/** A series of a chart by its name. */
export interface SeriesNamed {
  readonly series: string;
  /** Its place from 0 among the chart's series, where names do not tell them apart. */
  readonly at?: number;
}
/** Whether each point of a named series has its value written at it. */
export interface NamedLabels extends SeriesNamed {
  readonly shown: boolean;
}
