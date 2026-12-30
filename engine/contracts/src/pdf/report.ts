// doc.check on a PDF: Word's report shape with the PDF's card. The tool host checks a PDF's report against this
// schema, as it does a deck's against deck/report.ts, so a PDF's doc.check never fails Word's schema.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import type { DraftRev } from "@agentic-office/types";
import { CheckIdSchema, CheckResultSchema, type CheckId, type CheckResult } from "../checks.ts";
import { DraftRevSchema } from "../schemas.ts";
import { PdfCardSchema, type PdfCard } from "./card.ts";

export interface PdfCheckReport {
  readonly doc: string;
  readonly draft: DraftRev;
  readonly verdict: "pass" | "fail";
  readonly ran: readonly CheckId[];
  /** What no check here can see, in words: how Acrobat shows the form, how the file prints, the signer's trust. */
  readonly notChecked: readonly string[];
  readonly results: readonly CheckResult[];
  readonly card: PdfCard;
}

export const PdfCheckReportSchema: Schema<PdfCheckReport> = z.strictObject({
  doc: z.string(),
  draft: DraftRevSchema,
  verdict: z.enum(["pass", "fail"]),
  ran: z.array(CheckIdSchema),
  notChecked: z.array(z.string()),
  results: z.array(CheckResultSchema),
  card: PdfCardSchema,
});
