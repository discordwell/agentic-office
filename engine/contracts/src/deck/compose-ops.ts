// The schema of add_shapes with a composed op's parts: a piece's named parts and the rows that lay the op's shapes
// out, a part's table or chart, whose types are in
// @agentic-office/types (deck.ts, deck-compose.ts).
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import type { AddShapes } from "@agentic-office/types";
import { AnchorIdSchema, opt } from "../schemas.ts";
import { MarkSpanSchema } from "../ops.ts";
import { EmuSchema } from "./model-values.ts";

const color = z.string().min(1);
const BoxShape = z.strictObject({ x: EmuSchema, y: EmuSchema, w: EmuSchema, h: EmuSchema });

const words = { text: z.string(), marks: opt(z.array(MarkSpanSchema)) };
const WordsSchema = z.strictObject(words);

const PieceSlotsSchema = z.strictObject({
  order: z.array(z.enum(["label", "heading", "stat", "text"])),
  label: z.nullable(WordsSchema),
  heading: z.nullable(WordsSchema),
  stat: z.nullable(WordsSchema),
  icon: z.nullable(z.string()),
  number: z.nullable(z.string()),
  badge: z.nullable(WordsSchema),
  chip: z.nullable(WordsSchema),
  tone: z.nullable(z.enum(["tint", "plain", "dark", "accent", "none"])),
  bar: z.nullable(
    z.strictObject({
      values: z.array(z.number().min(0)).min(1),
      of: z.nullable(z.number().positive()),
      labels: z.array(WordsSchema),
    }),
  ),
});

const PartSchema = z.strictObject({
  share: z.nullable(z.number().positive()),
  title: z.nullable(WordsSchema),
  arrange: z.nullable(z.enum(["row", "column", "grid", "timeline"])),
  columns: z.nullable(z.number().int().min(1)),
  join: z.nullable(z.union([z.literal("arrow"), z.array(z.string())])),
  count: z.number().int().min(0),
  table: z.nullable(
    z.strictObject({
      rows: z.array(z.array(z.string())),
      emphasis: z.nullable(z.string()),
      badge: z.nullable(z.string()),
    }),
  ),
  chart: z.nullable(
    z.strictObject({
      chart: z.enum(["bar", "column", "line", "pie"]),
      title: opt(z.string()),
      categories: z.array(z.string()),
      series: z.array(
        z.strictObject({ name: z.string(), values: z.array(z.nullable(z.number())) }),
      ),
    }),
  ),
});

const ShapeRowSchema = z.strictObject({
  share: z.nullable(z.number().positive()),
  title: z.nullable(WordsSchema),
  parts: z.array(PartSchema).min(1),
});

const ShapeSchema = z.strictObject({
  geometry: z.enum(["rect", "roundRect", "ellipse", "chevron", "line", "arrow"]),
  preset: opt(z.string()),
  paragraphs: z.array(
    z.strictObject({
      ...words,
      sizePt: z.nullable(z.number().positive()),
      bold: z.nullable(z.boolean()),
      color: z.nullable(color),
    }),
  ),
  fill: z.nullable(color),
  line: z.nullable(color),
  color: z.nullable(color),
  sizePt: z.nullable(z.number().positive()),
  bold: z.nullable(z.boolean()),
  align: z.nullable(z.enum(["left", "center", "right"])),
  box: z.nullable(BoxShape),
  slots: z.nullable(PieceSlotsSchema),
});
export const ShapesOpSchema: Schema<AddShapes> = z.strictObject({
  op: z.literal("add_shapes"),
  anchor: AnchorIdSchema,
  shapes: z.array(ShapeSchema),
  arrange: z.nullable(z.enum(["row", "column", "grid", "timeline"])),
  columns: z.nullable(z.number().int().min(1)),
  area: z.nullable(BoxShape),
  gap: z.nullable(EmuSchema),
  height: z.nullable(EmuSchema),
  group: z.nullable(z.string()),
  rows: z.nullable(z.array(ShapeRowSchema)),
});
