// The flag of a table whose foot runs past its place, a part of DeckFlag: its schema joins DeckFlagSchema's union in
// projection.ts.
import { z } from "zod";
import type { Emu } from "@agentic-office/types";
import type { Schema } from "@agentic-office/tools";
import { EmuSchema } from "./model-values.ts";

/** The least text size a flag names to keep words inside; under it, rows or paragraphs on another slide do. */
export const LEAST_PT = 12;

/**
 * A table whose foot runs `by` past `foot`: its placeholder's (`slide` false), or the slide's for a table in none. What
 * keeps it inside: its text at `pt` points, of words of several sizes the smallest with the largest as `upTo`, null when
 * no size down to the least it names does, or its last `rows` rows on another slide, null when none do.
 */
export interface PastPlaceFlag {
  readonly flag: "past_place";
  readonly by: Emu;
  readonly foot: Emu;
  readonly slide: boolean;
  readonly pt: number | null;
  readonly upTo?: number | undefined;
  readonly rows: number | null;
}

export const PastPlaceFlagSchema: Schema<PastPlaceFlag> = z.strictObject({
  flag: z.literal("past_place"),
  by: EmuSchema,
  foot: EmuSchema,
  slide: z.boolean(),
  pt: z.nullable(z.number().positive()),
  upTo: z.optional(z.number().positive()),
  rows: z.nullable(z.number().int().min(1)),
});
