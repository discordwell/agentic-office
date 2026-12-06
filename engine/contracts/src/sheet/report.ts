// doc.check on a workbook: Word's report shape, with the workbook's card and what its checks never cover. Apart from
// card.ts, which checks.ts imports for the turn statement.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import type { DraftRev } from "@agentic-office/types";
import { CheckIdSchema, CheckResultSchema, type CheckId, type CheckResult } from "../checks.ts";
import { DraftRevSchema } from "../schemas.ts";
import {
  SheetCardSchema,
  SheetNotCheckedSchema,
  type SheetCard,
  type SheetNotChecked,
} from "./card.ts";

export interface SheetCheckReport {
  readonly doc: string;
  readonly draft: DraftRev;
  readonly verdict: "pass" | "fail";
  readonly ran: readonly CheckId[];
  /** Always present: whether Excel opens the file without repair, chart pictures, values computed on open, honesty. */
  readonly notChecked: readonly { readonly what: SheetNotChecked; readonly why: string }[];
  readonly results: readonly CheckResult[];
  readonly card: SheetCard;
}

export const SheetCheckReportSchema: Schema<SheetCheckReport> = z.strictObject({
  doc: z.string(),
  draft: DraftRevSchema,
  verdict: z.enum(["pass", "fail"]),
  ran: z.array(CheckIdSchema),
  notChecked: z.array(z.strictObject({ what: SheetNotCheckedSchema, why: z.string() })),
  results: z.array(CheckResultSchema),
  card: SheetCardSchema,
});
