// The lines a read prints under a sheet's line, whatever its view: the columns too narrow for their values, the notes,
// and the data validations.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";

const count = z.number().int().nonnegative();

/**
 * A column too narrow for some of its values: how many show "###", how many texts a filled neighbour cuts
 * off, its width, and the width that shows them all.
 */
export interface NarrowColumnLine {
  readonly col: string;
  readonly cells: number;
  readonly cut: number;
  readonly width: number;
  readonly needs: number;
}
/** A cell's note as a read shows it: its cell, its author and its text. */
export interface SheetNoteLine {
  readonly at: string;
  readonly author: string;
  readonly text: string;
}
/** A data validation: its cells, "A23:A37", and its rule, "list: Venue hire, Travel, Other". */
export interface SheetValidationLine {
  readonly at: string;
  readonly rule: string;
}

export const NarrowColumnLineSchema: Schema<NarrowColumnLine> = z.strictObject({
  col: z.string(),
  cells: count,
  cut: count,
  width: z.number(),
  needs: z.number(),
});
export const SheetNoteLineSchema: Schema<SheetNoteLine> = z.strictObject({
  at: z.string(),
  author: z.string(),
  text: z.string(),
});
export const SheetValidationLineSchema: Schema<SheetValidationLine> = z.strictObject({
  at: z.string(),
  rule: z.string(),
});
