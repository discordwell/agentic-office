// The operation on the figures of a chart in a Word document.
import type { AnchorId } from "./ids.ts";

/** A series of points: a value for each category, null for none. */
export interface ChartFigures {
  readonly name: string;
  readonly values: readonly (number | null)[];
  /** A scatter's: where each value stands across. Absent: where the series' points stand now. */
  readonly x?: readonly (number | null)[];
}
/**
 * Gives the chart that picture `picture` (1-based, as set_alt counts them) of the block draws another title, other
 * categories or other series; what is absent stays. `series` is every series the chart then draws, in its order: one
 * of a name the chart has is that series, one of a new name the series at its place where nothing else of the list is
 * that one, any other a new one. The chart's workbook takes the same figures. Not a revision, as Word tracks none of it.
 */
export interface SetChart {
  readonly op: "set_chart";
  readonly anchor: AnchorId;
  readonly picture: number;
  /** null takes the title off. */
  readonly title?: string | null;
  readonly categories?: readonly string[];
  readonly series?: readonly ChartFigures[];
}
