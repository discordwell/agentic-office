// deck.chart's wire schema and a chart in a new slide's fill, beside the other deck tools' inputs in deck-inputs.ts.
// One flat object at the root; unknown fields are refused.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import type {
  AxisEnds,
  ChartDress,
  ChartLegendAt,
  ChartSizePart,
  ChartStack,
  ChartTextPart,
  ChartTickLabels,
  NamedLabels,
  SeriesNamed,
  NamedPlace,
} from "@agentic-office/types";
import { opt } from "../schemas.ts";

/** The chart texts a size is set on, as ChartTextPart names them. */
export const CHART_TEXT_PARTS: readonly ChartTextPart[] = [
  "title",
  "category axis",
  "value axis",
  "date axis",
  "series axis",
  "category axis title",
  "value axis title",
  "date axis title",
  "series axis title",
  "data labels",
  "legend",
];
/** What a size is set on, as ChartSizePart names it. */
export const CHART_SIZE_PARTS: readonly ChartSizePart[] = [...CHART_TEXT_PARTS, "all"];
/** Where a chart's legend sits, as ChartLegendAt names it. */
export const CHART_LEGENDS: readonly ChartLegendAt[] = ["r", "t", "l", "b", "tr"];

/** Where the names of a chart's categories stand, as ChartTickLabels names it. */
export const CHART_TICK_LABELS: readonly ChartTickLabels[] = ["nextTo", "low", "high", "none"];

/** A number is inches; "2.5cm", "72pt" and "1.5in" are converted. */
type Length = number | string;
const length = z.union([z.number(), z.string()]);
const kinds = z.enum(["bar", "column", "line", "pie"]);
const series = z.array(
  z.strictObject({
    name: z.string(),
    values: z.array(z.nullable(z.number())),
    kept: opt(z.array(z.nullable(z.number().int().min(0)))),
    keptOf: opt(z.number().int().min(0)),
    format: opt(z.string().min(1)),
  }),
);
/** A series by its name, and its place from 0 where names do not tell them apart. */
const seriesNamed = { series: z.string(), at: opt(z.number().int().min(0)) };
/** What a named series of a chart is drawn as, and whether on the second value axis. */
export const SeriesPlaceSchema: Schema<NamedPlace> = z.strictObject({
  ...seriesNamed,
  as: z.enum(["column", "line", "area"]),
  second: z.boolean(),
});

const ends: Schema<AxisEnds> = z.strictObject({ min: z.nullable(z.number()), max: z.nullable(z.number()) });
const words = opt(z.nullable(z.string()));
/** A chart's titles, its axes' titles, its gridlines and its value axes' ends. */
export const ChartDressSchema: Schema<ChartDress> = z.strictObject({
  title: words,
  axisTitles: opt(z.strictObject({ category: words, value: words, second: words })),
  gridlines: opt(z.enum(["none", "values", "categories", "both"])),
  ends: opt(ends),
  secondEnds: opt(ends),
  firstAt: opt(z.enum(["top", "bottom"])),
});
/** Whether a named series' values are written at its points. */
export const NamedLabelsSchema: Schema<NamedLabels> = z.strictObject({ ...seriesNamed, shown: z.boolean() });
export const SeriesColourSchema: Schema<SeriesNamed & { readonly colour: string }> = z.strictObject({ ...seriesNamed, colour: z.string() });

/** A new chart in a content placeholder of a new slide. */
export interface DeckChartFill {
  readonly chart: "bar" | "column" | "line" | "pie";
  readonly title?: string;
  readonly categories: readonly string[];
  readonly series: readonly {
    readonly name: string;
    readonly values: readonly (number | null)[];
    /** The format code its own values are drawn in; absent: the chart's. */
    readonly format?: string;
  }[];
  readonly numberFormat?: string;
  /** A bar or column chart's series one on another. */
  readonly stack?: ChartStack;
  /** Its series drawn as another kind than the chart's, or on a second value axis at the right. */
  readonly seriesPlaces?: readonly NamedPlace[];
  /** Its value axis and gridlines are drawn, and no values at its points, however few it has. */
  readonly axes?: true;
  /** Its alt text, for people who cannot see it. */
  readonly alt?: string;
}
/**
 * One of: `chart` with `expect` to change a chart's data, or with `sizes`, `seriesColours`, `seriesPlaces`, `valueAxis`, `stack`,
 * `legend`, `tickLabels`, `textColour`, `dress` and `seriesLabels` its look;
 * `add` with `slide` to make a new chart. A category sent as a number is taken as its text; a scatter's categories are
 * its x values.
 */
export interface DeckChartInput {
  readonly doc?: string;
  readonly base: number;
  readonly ops: readonly {
    readonly chart?: string;
    readonly expect?: string;
    readonly add?: "bar" | "column" | "line" | "pie" | "scatter";
    readonly slide?: string;
    readonly into?: string;
    readonly x?: Length;
    readonly y?: Length;
    readonly w?: Length;
    readonly h?: Length;
    readonly title?: string;
    readonly categories?: readonly (string | number)[];
    /**
     * `kept`: with `chart`, for each value the point from 0 whose stored number it keeps, or null; `keptOf`: of which
     * of the chart's series, from 0, where it is not the one of this name.
     */
    readonly series?: readonly {
      readonly name: string;
      readonly values: readonly (number | null)[];
      readonly kept?: readonly (number | null)[];
      readonly keptOf?: number;
      readonly format?: string;
    }[];
    readonly remove?: readonly string[];
    /** `series` is every series of the chart, in its order, each under the name it now takes; its look stays. */
    readonly inPlace?: true;
    readonly colours?: "position" | "series";
    /** Every series the chart holds after the op, by name, in the order it draws them. */
    readonly order?: readonly string[];
    /** Where names do not tell its series apart: each it then holds, its own by place from 0, a new one by name. */
    readonly after?: readonly (number | string)[];
    readonly alt?: string;
    readonly numberFormat?: string;
    /** Each text's size in points, by the part of the chart it is; `all` sizes every text not named beside it. */
    readonly sizes?: readonly { readonly part: ChartSizePart; readonly pt: number }[];
    /** A series' colour by its name: a theme colour such as accent1, or six hex digits. */
    readonly seriesColours?: readonly (SeriesNamed & { readonly colour: string })[];
    /** A series among columns, lines and areas drawn as another of them, or on a second value axis at the right. */
    readonly seriesPlaces?: readonly NamedPlace[];
    /** Where the value axis starts and ends, null for an end the application sets. */
    readonly valueAxis?: { readonly min: number | null; readonly max: number | null };
    /** A bar, column or area chart's series one on another; null: side by side. */
    readonly stack?: ChartStack | null;
    /** Where the legend sits, as c:legendPos holds it: r, t, l, b or tr; null: none. */
    readonly legend?: ChartLegendAt | null;
    /** Where the names of its categories stand: next to the axis, or at the low or high end of the values. */
    readonly tickLabels?: ChartTickLabels;
    /** Its titles, its gridlines and its value axes' ends. */
    readonly dress?: ChartDress;
    /** Whether each named series' values are written at its points. */
    readonly seriesLabels?: readonly NamedLabels[];
    /** With `add`: its value axis and gridlines are drawn, and no values at its points, however few it has. */
    readonly axes?: true;
    /** The colour of its words but those inside its bars and slices: a theme colour such as bg1, or six hex digits. */
    readonly textColour?: string;
  }[];
  readonly note?: string;
}
export const ChartFillSchema: Schema<DeckChartFill> = z.strictObject({
  chart: kinds,
  title: opt(z.string()),
  categories: z.array(z.string()),
  series,
  numberFormat: opt(z.string().min(1)),
  stack: opt(z.enum(["stacked", "percent"])),
  seriesPlaces: opt(z.array(SeriesPlaceSchema)),
  axes: opt(z.literal(true)),
  alt: opt(z.string()),
});
export const DeckChartInputSchema: Schema<DeckChartInput> = z.strictObject({
  doc: opt(z.string()),
  base: z.number().int().min(0),
  ops: z.array(
    z.strictObject({
      chart: opt(z.string()),
      expect: opt(z.string()),
      add: opt(z.enum(["bar", "column", "line", "pie", "scatter"])),
      slide: opt(z.string()),
      into: opt(z.string()),
      x: opt(length),
      y: opt(length),
      w: opt(length),
      h: opt(length),
      title: opt(z.string()),
      categories: opt(z.array(z.union([z.string(), z.number()]))),
      series: opt(series),
      remove: opt(z.array(z.string())),
      inPlace: opt(z.literal(true)),
      colours: opt(z.enum(["position", "series"])),
      order: opt(z.array(z.string())),
      after: opt(z.array(z.union([z.number().int().min(0), z.string()]))),
      alt: opt(z.string()),
      numberFormat: opt(z.string().min(1)),
      sizes: opt(z.array(z.strictObject({ part: z.enum(CHART_SIZE_PARTS), pt: z.number() }))),
      seriesColours: opt(z.array(SeriesColourSchema)),
      seriesPlaces: opt(z.array(SeriesPlaceSchema)),
      valueAxis: opt(z.strictObject({ min: z.nullable(z.number()), max: z.nullable(z.number()) })),
      stack: opt(z.nullable(z.enum(["stacked", "percent"]))),
      legend: opt(z.nullable(z.enum(CHART_LEGENDS))),
      tickLabels: opt(z.enum(CHART_TICK_LABELS)),
      dress: opt(ChartDressSchema),
      seriesLabels: opt(z.array(NamedLabelsSchema)),
      axes: opt(z.literal(true)),
      textColour: opt(z.string()),
    }),
  ),
  note: opt(z.string()),
});
