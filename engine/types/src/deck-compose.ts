// A composed slide: pieces with named parts (a label, a heading, a big figure, text, an icon or number in a circle, a
// badge, a bar, a chip) laid out by a small grid inside the slide's content area: rows stacked down the area, each
// row's parts side by side, each part's pieces in a row, a column, a grid or a timeline, joined by arrows or operators.
// The core sizes the pieces' type to the area and their boxes to their words. A part may instead hold a table, one
// column or row emphasised, or a native chart.
import type { SeriesNamed } from "./chart-dress.ts";
import type { MarkSpan } from "./ops.ts";
import type { ChartSeriesPlace, ChartStack } from "./sheet.ts";

/** Words of a new shape, and the spans of them the agent marked, each shown over the look the words have there. */
export interface ShapeWords {
  readonly text: string;
  readonly marks?: readonly MarkSpan[];
  /** Typed as a point of a list, with a bullet before it, which `text` does not hold. */
  readonly bullet?: true;
}

/** How a card is drawn: tint the theme's light fill (bg2), plain white with a hairline, dark the title colour (tx2)
 * with light text, accent accent1 with light text, none no box at all (a line of text or an icon row on the slide). */
export type PieceTone = "tint" | "plain" | "dark" | "accent" | "none";

/** Bars on one scale: each value a bar with its label; with `of`, one value filled in a track of that whole. */
export interface PieceBar {
  readonly values: readonly number[];
  readonly of: number | null;
  readonly labels: readonly ShapeWords[];
}

/** A card's words: its label, heading and stat, and `text` for each of its text paragraphs in turn. */
export type PiecePart = "label" | "heading" | "stat" | "text";

/** A piece's named parts, each null when not sent. */
export interface PieceSlots {
  /**
   * The order its words were written in, drawn so down the card; what it leaves out follows as label, heading, stat,
   * then the text paragraphs not yet drawn.
   */
  readonly order: readonly PiecePart[];
  readonly label: ShapeWords | null;
  readonly heading: ShapeWords | null;
  readonly stat: ShapeWords | null;
  /** A Lucide icon's name or a word for one, resolved at plan. */
  readonly icon: string | null;
  readonly number: string | null;
  readonly badge: ShapeWords | null;
  readonly chip: ShapeWords | null;
  readonly tone: PieceTone | null;
  readonly bar: PieceBar | null;
}

/** What stands between a part's pieces: an arrow, or one operator each, such as "+", "=" or "−". */
export type PieceJoin = "arrow" | readonly string[];

export type PartArrange = "row" | "column" | "grid" | "timeline";

/** A chart's series as the agent gives them: one value per category, null for an empty point. */
export interface DeckChartSeriesIn {
  readonly name: string;
  readonly values: readonly (number | null)[];
  /** The format code its own values are drawn in, "0%" beside a chart's "#,##0"; absent: the chart's. */
  readonly format?: string;
}
/** A series of a chart that stands, given again. */
export interface DeckChartSeriesAgain extends DeckChartSeriesIn {
  /**
   * For each value, the point from 0 of the series as it stands whose number it keeps, which its own number format may
   * draw rounded, or null for one given anew. Absent: every value is given anew.
   */
  readonly kept?: readonly (number | null)[];
  /** Whose points `kept` counts, from 0 in the chart's series as they stand; absent: the series of this name. */
  readonly keptOf?: number;
}
/** A new chart for a slide's content placeholder, or for a composed part. */
export interface ChartFill {
  readonly chart: NewChartKind;
  readonly title?: string;
  readonly categories: readonly string[];
  readonly series: readonly DeckChartSeriesIn[];
  /** The values' format code, "$#,##0"; absent: separators, and the sign the chart's words name. */
  readonly numberFormat?: string;
  /** A bar or column chart's series one on another; absent: side by side. */
  readonly stack?: ChartStack;
  /** Its series among columns, lines and areas drawn as another of them, or on a second value axis at the right. */
  readonly seriesPlaces?: readonly NamedPlace[];
  /** Its value axis and gridlines are drawn, and no values at its points, however few it has. */
  readonly axes?: true;
  /** Its alt text, for people who cannot see it. */
  readonly alt?: string;
}
/** A series' place by its name. */
export interface NamedPlace extends ChartSeriesPlace, SeriesNamed {}
/** The chart types deck.chart makes. A scatter's categories are its x values, numbers as text. */
export type NewChartKind = "bar" | "column" | "line" | "pie" | "scatter";

/** A chart's text a size is set on: its title, an axis's labels or title, its data labels, its legend. */
export type ChartTextPart =
  | "title"
  | "category axis"
  | "value axis"
  | "date axis"
  | "series axis"
  | "category axis title"
  | "value axis title"
  | "date axis title"
  | "series axis title"
  | "data labels"
  | "legend";
/** What a size in a chart's look is set on: one of its texts, or `all` of them but those the look names. */
export type ChartSizePart = ChartTextPart | "all";

/** A comparison table in a part: its rows, the first its header, and the column or row emphasised with a badge. */
export interface PartTable {
  readonly rows: readonly (readonly string[])[];
  /** A header cell's text, which emphasises its column, or a first column cell's, its row; null for none. */
  readonly emphasis: string | null;
  /** The words over the emphasised column's or row's first cell, such as "Recommended". */
  readonly badge: string | null;
}

/** One part of a row: the next `count` pieces of the op's shapes, laid out by `arrange`, over a `title` line. */
export interface ShapePart {
  /** Its share of the row's width; null: an equal share. */
  readonly share: number | null;
  readonly title: ShapeWords | null;
  readonly arrange: PartArrange | null;
  readonly columns: number | null;
  readonly join: PieceJoin | null;
  readonly count: number;
  /** A table or a chart in the part's place, its count 0. */
  readonly table: PartTable | null;
  readonly chart: ChartFill | null;
}

/** One row of a composed slide, its parts side by side. */
export interface ShapeRow {
  /** A row with a table or a chart: its share of the height left once every row has its need; null: by that need. */
  readonly share: number | null;
  readonly title: ShapeWords | null;
  readonly parts: readonly ShapePart[];
}
