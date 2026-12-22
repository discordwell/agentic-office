// deck.shapes' wire schema: one flat object at the root, as every deck tool's. A piece is a shape with text,
// or a composed piece with named parts; an op lays its pieces out by `arrange`, or by `rows` and `parts`, a small grid
// inside the slide's content area, with no recursion in the schema, or holds a drawing as SVG. A part holds pieces, a table with one column or
// row emphasised, or a chart.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import type { ConnectSide } from "@agentic-office/types";
import { opt } from "../schemas.ts";
import { ChartFillSchema, type DeckChartFill } from "./deck-chart-inputs.ts";
import type { Length } from "./deck-inputs.ts";

export type ShapeKind = "rectangle" | "rounded" | "ellipse" | "chevron" | "line" | "arrow";
export type PieceToneInput = "tint" | "plain" | "dark" | "accent" | "none";
export type ArrangeInput = "row" | "column" | "grid" | "timeline";
export interface DeckShapeText {
  readonly text: string;
  readonly size?: number;
  readonly bold?: boolean;
  readonly color?: string;
}
export interface DeckBarInput {
  readonly values: readonly number[];
  readonly of?: number;
  readonly labels?: readonly string[];
}
export interface DeckShapeInput {
  readonly shape?: ShapeKind;
  /** Any preset shape by its name in the file, `diamond`, in place of `shape`; its colours may be six hex digits. */
  readonly preset?: string;
  readonly text?: string | readonly (string | DeckShapeText)[];
  /** A composed piece's words in the order drawn down its card, `text` once for each text paragraph in turn. */
  readonly order?: readonly ("label" | "heading" | "stat" | "text")[];
  readonly label?: string;
  readonly heading?: string;
  readonly stat?: string;
  readonly icon?: string;
  readonly number?: number | string;
  readonly badge?: string;
  readonly chip?: string;
  readonly tone?: PieceToneInput;
  readonly bar?: DeckBarInput;
  readonly fill?: string;
  readonly line?: string;
  readonly color?: string;
  readonly size?: number;
  readonly bold?: boolean;
  readonly align?: "left" | "center" | "right";
  readonly x?: Length;
  readonly y?: Length;
  readonly w?: Length;
  readonly h?: Length;
}
/** A part of a row: its pieces, how they are laid out and joined, its share of the row's width; or a table or chart. */
export interface DeckPartInput {
  readonly shapes?: readonly DeckShapeInput[];
  readonly table?: readonly (readonly string[])[];
  readonly emphasis?: string;
  readonly badge?: string;
  readonly chart?: DeckChartFill;
  readonly arrange?: ArrangeInput;
  readonly columns?: number;
  readonly join?: "arrow" | readonly string[];
  readonly title?: string;
  readonly share?: number;
}
/** A row: its parts side by side, or its own shapes as one part. */
export interface DeckRowInput {
  readonly parts?: readonly DeckPartInput[];
  readonly shapes?: readonly DeckShapeInput[];
  readonly table?: readonly (readonly string[])[];
  readonly emphasis?: string;
  readonly badge?: string;
  readonly chart?: DeckChartFill;
  readonly arrange?: ArrangeInput;
  readonly columns?: number;
  readonly join?: "arrow" | readonly string[];
  readonly title?: string;
  readonly share?: number;
}
/** An end of a connector: its piece by anchor, and the side it leaves or meets. */
export interface DeckConnectorEnd {
  readonly anchor: string;
  readonly side?: ConnectSide;
}
/** A place on the slide, from its top left. */
export interface DeckPointInput {
  readonly x: Length;
  readonly y: Length;
}
/**
 * A connector between two pieces of the slide `add` names, or one that stands, `of`, led to others; or a line that
 * joins nothing, between two `points`, in the way its arrowhead points.
 */
export interface DeckConnectorInput {
  readonly of?: { readonly anchor: string; readonly expect: string };
  readonly from?: DeckConnectorEnd;
  readonly to?: DeckConnectorEnd;
  readonly points?: { readonly from: DeckPointInput; readonly to: DeckPointInput };
  readonly run?: "straight" | "elbow" | "curved";
  readonly heads?: "to" | "both" | "none";
  readonly color?: string;
  readonly width?: number;
  readonly dash?: "solid" | "dash" | "dot";
  readonly text?: string;
}
export interface DeckShapesInput {
  readonly doc?: string;
  readonly base: number;
  readonly ops: readonly {
    readonly add: string;
    readonly connector?: DeckConnectorInput;
    readonly shapes?: readonly DeckShapeInput[];
    readonly rows?: readonly DeckRowInput[];
    readonly parts?: readonly DeckPartInput[];
    readonly arrange?: ArrangeInput;
    readonly columns?: number;
    readonly join?: "arrow" | readonly string[];
    readonly at?: {
      readonly x: Length;
      readonly y: Length;
      readonly w: Length;
      readonly h: Length;
    };
    readonly gap?: Length;
    readonly height?: Length;
    readonly group?: string;
    /** A drawing as SVG in place of shapes, with the alt text it needs; `group` is its name. */
    readonly svg?: string;
    readonly alt?: string;
  }[];
  readonly note?: string;
}

const length = z.union([z.number(), z.string()]);
const text = z.strictObject({
  text: z.string(),
  size: opt(z.number()),
  bold: opt(z.boolean()),
  color: opt(z.string()),
});
const arrange = opt(z.enum(["row", "column", "grid", "timeline"]));
const join = opt(z.union([z.literal("arrow"), z.array(z.string())]));
const shape = z.strictObject({
  shape: opt(z.enum(["rectangle", "rounded", "ellipse", "chevron", "line", "arrow"])),
  preset: opt(z.string()),
  text: opt(z.union([z.string(), z.array(z.union([z.string(), text]))])),
  order: opt(z.array(z.enum(["label", "heading", "stat", "text"]))),
  label: opt(z.string()),
  heading: opt(z.string()),
  stat: opt(z.string()),
  icon: opt(z.string()),
  number: opt(z.union([z.number(), z.string()])),
  badge: opt(z.string()),
  chip: opt(z.string()),
  tone: opt(z.enum(["tint", "plain", "dark", "accent", "none"])),
  bar: opt(
    z.strictObject({
      values: z.array(z.number()),
      of: opt(z.number()),
      labels: opt(z.array(z.string())),
    }),
  ),
  fill: opt(z.string()),
  line: opt(z.string()),
  color: opt(z.string()),
  size: opt(z.number()),
  bold: opt(z.boolean()),
  align: opt(z.enum(["left", "center", "right"])),
  x: opt(length),
  y: opt(length),
  w: opt(length),
  h: opt(length),
});
const frames = {
  table: opt(z.array(z.array(z.string()))),
  emphasis: opt(z.string()),
  badge: opt(z.string()),
  chart: opt(ChartFillSchema),
};
const part = z.strictObject({
  shapes: opt(z.array(shape)),
  ...frames,
  arrange,
  columns: opt(z.number().int()),
  join,
  title: opt(z.string()),
  share: opt(z.number()),
});
const row = z.strictObject({
  parts: opt(z.array(part)),
  shapes: opt(z.array(shape)),
  ...frames,
  arrange,
  columns: opt(z.number().int()),
  join,
  title: opt(z.string()),
  share: opt(z.number()),
});
/** The sides a connector joins a piece by. */
export const CONNECT_SIDES: readonly [ConnectSide, ...ConnectSide[]] = [
  "top",
  "right",
  "bottom",
  "left",
  "top left",
  "top right",
  "bottom left",
  "bottom right",
];
const end = opt(z.strictObject({ anchor: z.string(), side: opt(z.enum(CONNECT_SIDES)) }));
const point = z.strictObject({ x: length, y: length });
const connector = z.strictObject({
  of: opt(z.strictObject({ anchor: z.string(), expect: z.string() })),
  from: end,
  to: end,
  points: opt(z.strictObject({ from: point, to: point })),
  run: opt(z.enum(["straight", "elbow", "curved"])),
  heads: opt(z.enum(["to", "both", "none"])),
  color: opt(z.string()),
  width: opt(z.number().positive()),
  dash: opt(z.enum(["solid", "dash", "dot"])),
  text: opt(z.string()),
});
export const DeckShapesInputSchema: Schema<DeckShapesInput> = z.strictObject({
  doc: opt(z.string()),
  base: z.number().int().min(0),
  ops: z.array(
    z.strictObject({
      add: z.string(),
      connector: opt(connector),
      shapes: opt(z.array(shape)),
      rows: opt(z.array(row)),
      parts: opt(z.array(part)),
      arrange,
      columns: opt(z.number().int()),
      join,
      at: opt(z.strictObject({ x: length, y: length, w: length, h: length })),
      gap: opt(length),
      height: opt(length),
      group: opt(z.string()),
      svg: opt(z.string()),
      alt: opt(z.string()),
    }),
  ),
  note: opt(z.string()),
});
