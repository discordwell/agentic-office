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
  /** Its value: the answer written into the page there (note null), or the note of ours typed in it. */
  readonly written: { readonly note: AnchorId | null; readonly text: string } | null;
}

export const PlaceViewSchema: Schema<PlaceView> = z.strictObject({
  anchor: AnchorIdSchema,
  kind: z.enum(["box", "boxes", "square"]),
  label: z.string(),
  boxes: z.number().int().min(1),
  written: z.nullable(z.strictObject({ note: z.nullable(AnchorIdSchema), text: z.string() })),
});
