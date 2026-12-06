// What a deck receipt notes beside its changes: a repair with exactly one right answer, recorded, not refused. The
// shared anchor_braces, field_alias and doc_defaulted repairs stay the shared input_repaired note.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import type { AnchorId } from "@agentic-office/types";
import { ReceiptNoteSchema, type ReceiptNote } from "../receipt-notes.ts";
import { AnchorIdSchema } from "../schemas.ts";

export type DeckRepairRule =
  /** "2.5cm", "72pt", "1.5in" and 1.5 all become EMU, rounded to whole EMU. */
  | "unit_converted"
  /** A hex equal to a theme colour on the target's slide, written as a reference. */
  | "color_as_slot"
  /** The theme's heading or body face sent by name, written as +mj-lt or +mn-lt. */
  | "font_as_theme"
  /** A title or a one-paragraph cell named where a paragraph is wanted. */
  | "piece_to_paragraph"
  /** A slide named as an insert target when it has exactly one content placeholder. */
  | "slide_to_content"
  /** A new bullet's text that starts with "• ", "- " or "1. " in a body whose level draws a bullet. */
  | "bullet_char_stripped";
export interface DeckReceiptNote {
  readonly note: "deck_repaired";
  readonly rule: DeckRepairRule;
  readonly field: string;
  readonly from: string;
  readonly to: string;
  readonly anchor: AnchorId | null;
}
/** What a deck receipt's notes hold: the shared notes and the deck's repairs. */
export type DeckNote = ReceiptNote | DeckReceiptNote;

export const DeckRepairRuleSchema: Schema<DeckRepairRule> = z.enum([
  "unit_converted",
  "color_as_slot",
  "font_as_theme",
  "piece_to_paragraph",
  "slide_to_content",
  "bullet_char_stripped",
]);
export const DeckReceiptNoteSchema: Schema<DeckReceiptNote> = z.strictObject({
  note: z.literal("deck_repaired"),
  rule: DeckRepairRuleSchema,
  field: z.string(),
  from: z.string(),
  to: z.string(),
  anchor: z.nullable(AnchorIdSchema),
});
export const DeckNoteSchema: Schema<DeckNote> = z.union([ReceiptNoteSchema, DeckReceiptNoteSchema]);
