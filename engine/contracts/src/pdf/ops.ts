// The schemas of PdfOp, whose types are in @agentic-office/types (types/src/pdf.ts), and of the values an op
// names. The batch, its key and the proposal entry are in batch.ts.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import { STAMP_PLACES, type BlankPage, type StampAt } from "@agentic-office/types";
import { opt } from "../schemas.ts";
export const BlankPageSchema: Schema<BlankPage> = z.strictObject({
  paper: z.enum(["A4", "Letter"]).nullable(),
  landscape: z.boolean().nullable(),
  size: opt(z.tuple([z.number().positive(), z.number().positive()])),
});
export const StampAtSchema: Schema<StampAt> = z.enum(STAMP_PLACES);
