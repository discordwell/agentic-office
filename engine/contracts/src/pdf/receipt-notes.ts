// What a PDF receipt notes beside its changes: a defect with exactly one right repair, recorded, not refused. A value
// with two readings is refused, never guessed. The shared anchor_braces, field_alias and doc_defaulted repairs stay
// the shared input_repaired note.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import type { AnchorId, DraftRev } from "@agentic-office/types";
import { ReceiptNoteSchema, type ReceiptNote } from "../receipt-notes.ts";
import { AnchorIdSchema, DraftRevSchema } from "../schemas.ts";

export type PdfRepairRule =
  /** A field's full name becomes its anchor. */
  | "field_by_name"
  /** "p3", "P3" and "page 3" become "3". */
  | "page_normalized"
  /** A value equal to one choice's shown text or export value, after folding and trimming. */
  | "choice_folded"
  /** "yes", "x", "checked", "on", true and the on-state's own name mean on; "no", "off", "" and false mean off. */
  | "checkbox_word"
  /** A value with exactly one parse under the field's format, stored as Acrobat's keystroke script would leave it. */
  | "format_applied"
  /** Digits sent without a mask's separators take them. */
  | "mask_applied"
  /** Spaces and dashes removed from a digits-only value for a comb or MaxLen field whose format is digits. */
  | "comb_stripped";
export type PdfReceiptNote =
  | {
      readonly note: "pdf_repaired";
      readonly target: string;
      readonly sent: string;
      readonly stored: string;
      readonly rule: PdfRepairRule;
    }
  /** An item whose value equals the field's value now, skipped. */
  | { readonly note: "already_set"; readonly field: AnchorId }
  /** A page number read on an older draft: "page 17 in draft 1 is page 1 now". */
  | {
      readonly note: "page_moved";
      readonly page: number;
      readonly base: DraftRev;
      readonly now: number;
    }
  /** The fields that share a target's XFA node, written with it. */
  | { readonly note: "xfa_shared"; readonly field: AnchorId; readonly with: readonly AnchorId[] }
  /** A value written to a field whose format is a script a save does not run: it is drawn as stored. */
  | { readonly note: "format_not_run"; readonly field: AnchorId };
/** What a PDF receipt's notes hold: the shared notes and the PDF's. */
export type PdfNote = ReceiptNote | PdfReceiptNote;

export const PdfRepairRuleSchema: Schema<PdfRepairRule> = z.enum([
  "field_by_name",
  "page_normalized",
  "choice_folded",
  "checkbox_word",
  "format_applied",
  "mask_applied",
  "comb_stripped",
]);
const page = z.number().int().min(1);
export const PdfReceiptNoteSchema: Schema<PdfReceiptNote> = z.union([
  z.strictObject({
    note: z.literal("pdf_repaired"),
    target: z.string(),
    sent: z.string(),
    stored: z.string(),
    rule: PdfRepairRuleSchema,
  }),
  z.strictObject({ note: z.literal("already_set"), field: AnchorIdSchema }),
  z.strictObject({ note: z.literal("page_moved"), page, base: DraftRevSchema, now: page }),
  z.strictObject({
    note: z.literal("xfa_shared"),
    field: AnchorIdSchema,
    with: z.array(AnchorIdSchema).min(1),
  }),
  z.strictObject({ note: z.literal("format_not_run"), field: AnchorIdSchema }),
]);
export const PdfNoteSchema: Schema<PdfNote> = z.union([ReceiptNoteSchema, PdfReceiptNoteSchema]);
