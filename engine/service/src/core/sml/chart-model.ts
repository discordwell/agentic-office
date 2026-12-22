// A chart frame of a sheet's drawing as the workbook model holds it (core/sml/charts.ts reads it).
import type { Area, AxisEnds, ChartFirstAt, ChartGridlines, ChartKind, ChartSeriesPlace, ChartStack, PartName } from "@agentic-office/types";

/** How far a drawing's frame reaches, in points, from the top left corner of the cell it starts in. */
export interface FrameSize {
  readonly right: number;
  readonly down: number;
}

/**
 * A series' references as stored, "Summary!$C$4:$C$10"; a typed name or value in quotes, as is a name stored as a
 * reference to no cell (a defined name), which reads as the text it shows; null when it has none.
 */
export interface ChartSeriesModel {
  readonly name: string | null;
  readonly categories: string | null;
  readonly values: string | null;
}
/** What a series is drawn in, beside its cells. */
export interface ChartSeriesLook {
  /** Its points are labelled. */
  readonly labels: boolean;
  /** The colour it states, a theme colour's name or six hex digits, where that is not its place's own; null: that one. */
  readonly colour: string | null;
}
/** One chart frame of a sheet's drawing (core/sml/charts.ts). kind null: the core keeps it as it is, for `why`. */
export interface ChartModel {
  /** From 1, in the drawing's order. */
  readonly n: number;
  readonly drawing: PartName;
  /** The relationship id the frame names in the drawing. */
  readonly rid: string;
  readonly part: PartName;
  /** The cells its anchor spans, from 1; null for an absolute anchor. */
  readonly at: Area | null;
  /** Of a frame held by one corner and a size, whose `at` is that corner's cell alone. */
  readonly size?: FrameSize;
  /** The plot elements' local names: "barChart". */
  readonly plots: readonly string[];
  readonly kind: ChartKind | null;
  readonly why: string | null;
  readonly title: string | null;
  readonly series: readonly ChartSeriesModel[];
  /** Each series' look, in their order. */
  readonly looks: readonly ChartSeriesLook[];
  /** Its axis titles; null when it has none. */
  readonly axes: { readonly categories: string | null; readonly values: string | null } | null;
  /** What each series of columns, lines or areas is drawn as, and on which value axis; null for another chart. */
  readonly places: readonly ChartSeriesPlace[] | null;
  /** The second value axis's title; null with none. */
  readonly secondTitle: string | null;
  /** The axes its gridlines run from; null for a chart with no axes. */
  readonly gridlines: ChartGridlines | null;
  /** Where its value axis and its second one start and end; null for one it has not. */
  readonly ends: AxisEnds | null;
  readonly secondEnds: AxisEnds | null;
  /** Its legend's c:legendPos; null when it has no legend. */
  readonly legend: string | null;
  /** Where the labels of its axis across sit, c:tickLblPos, "nextTo" when stated nowhere; null with no such axis. */
  readonly tickLabels: string | null;
  /** The code its value axis draws in, else its data labels, else its values' own; null for General or a pie. */
  readonly numberFormat: string | null;
  /** How its series stack; null where they stand side by side or it cannot stack them. */
  readonly stack: ChartStack | null;
  /** A bar chart's end for its first category, by its category axis's c:orientation; null for another chart. */
  readonly firstAt: ChartFirstAt | null;
  /** Every series writes its values at its points; false where none or only some do. */
  readonly labelled: boolean;
  /** Its frame's alternative text; null for none. */
  readonly alt: string | null;
}
