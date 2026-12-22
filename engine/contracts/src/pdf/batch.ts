// A PDF batch: one call is one batch, applied all or none in fixed phases, and its key. Every page number,
// anchor, quote and expect in it names draft `base`, whatever earlier items of the same batch do.
import { z } from "zod";
import { CallIdSchema, type Schema } from "@agentic-office/tools";
import type {
  CallId,
  DraftRev,
  IdempotencyKey,
  OpId,
  PdfOp,
  ProposalId,
} from "@agentic-office/types";
import { keyOfNormalized } from "../idempotency.ts";
import { DraftRevSchema, opt, OpIdSchema } from "../schemas.ts";
import { PdfOpSchema } from "./ops.ts";

/** Every field of a form of hundreds of pages, or a note on each of its lines, goes in one save. Above it, limit_exceeded. */
export const PDF_MAX_OPS = 5000;
/** 1 to PDF_MAX_OPS ops: one per filled field, note, page item or mark. */
export interface PdfBatch {
  readonly base: DraftRev;
  readonly ops: readonly PdfOp[];
  readonly note?: string;
}
/** A PDF op as the proposal records it, with the base it was read at, so replay and doc.revert map it again. */
export interface PdfSource {
  readonly pdf: PdfOp;
  readonly base: DraftRev;
}
export interface PdfProposalEntry {
  readonly op: OpId;
  readonly call: CallId;
  readonly source: PdfSource;
  readonly state: "live" | "reverted" | "displaced";
}

/** Keys sorted and absent optionals left out, so two spellings of one operation hash alike. */
function canonical(value: unknown): unknown {
  if (Array.isArray(value)) return value.map(canonical);
  if (typeof value !== "object" || value === null) return value;
  return Object.fromEntries(
    Object.entries(value)
      .filter(([, v]) => v !== undefined)
      .sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0))
      .map(([k, v]) => [k, canonical(v)]),
  );
}

/** As for Word and the deck: over the normalized operations; base and note left out. The same call resent dedupes. */
export function derivePdfIdempotencyKey(proposal: ProposalId, batch: PdfBatch): IdempotencyKey {
  return keyOfNormalized(proposal, batch.ops.map(canonical));
}

export const PdfBatchSchema: Schema<PdfBatch> = z.strictObject({
  base: DraftRevSchema,
  ops: z.array(PdfOpSchema).min(1).max(PDF_MAX_OPS),
  note: opt(z.string()),
});
export const PdfSourceSchema: Schema<PdfSource> = z.strictObject({
  pdf: PdfOpSchema,
  base: DraftRevSchema,
});
export const PdfProposalEntrySchema: Schema<PdfProposalEntry> = z.strictObject({
  op: OpIdSchema,
  call: CallIdSchema,
  source: PdfSourceSchema,
  state: z.enum(["live", "reverted", "displaced"]),
});
