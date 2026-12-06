// doc.check on a deck: Word's report shape, with the deck's card and what its checks never cover. The tool host checks
// a deck's report against this schema, as it does a workbook's against sheet/report.ts.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import type { DraftRev } from "@agentic-office/types";
import { CheckIdSchema, CheckResultSchema, type CheckId, type CheckResult } from "../checks.ts";
import { DraftRevSchema } from "../schemas.ts";
import { DeckCardSchema, type DeckCard } from "./card.ts";

export interface DeckCheckReport {
  readonly doc: string;
  readonly draft: DraftRev;
  readonly verdict: "pass" | "fail";
  readonly ran: readonly CheckId[];
  readonly notChecked: readonly string[];
  readonly results: readonly CheckResult[];
  readonly card: DeckCard;
}

export const DeckCheckReportSchema: Schema<DeckCheckReport> = z.strictObject({
  doc: z.string(),
  draft: DraftRevSchema,
  verdict: z.enum(["pass", "fail"]),
  ran: z.array(CheckIdSchema),
  notChecked: z.array(z.string()),
  results: z.array(CheckResultSchema),
  card: DeckCardSchema,
});
