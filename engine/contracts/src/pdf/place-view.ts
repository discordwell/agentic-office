// A place a page of a file with no form fields prints for an answer, as the read shows it: its anchor, its kind, the
// printed words that ask for it, its boxes, and the note of ours written in it, with its text.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import type { AnchorId } from "@agentic-office/types";
import { AnchorIdSchema } from "../schemas.ts";

/** A box, a row of boxes that take one character each, or a tick square. */
export interface PlaceView {
  readonly anchor: AnchorId;
  readonly kind: "box" | "boxes" | "square";
  readonly label: string;
  /** How many boxes a row of them has; 1 for a box or a square. */
  readonly boxes: number;
  readonly written: { readonly note: AnchorId; readonly text: string } | null;
}

export const PlaceViewSchema: Schema<PlaceView> = z.strictObject({
  anchor: AnchorIdSchema,
  kind: z.enum(["box", "boxes", "square"]),
  label: z.string(),
  boxes: z.number().int().min(1),
  written: z.nullable(z.strictObject({ note: AnchorIdSchema, text: z.string() })),
});
