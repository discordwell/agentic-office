// The wire schema an arm changes: doc.finish's with a claimed change's `anchor` optional (T2, finish with the writes).
// It stays one flat object at the root, and every other field is the control's.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import { opt } from "../schemas.ts";
import type { ClaimedChange, FinishInput } from "./inputs.ts";
import { ClaimedGapSchema, ClaimedQuestionSchema } from "./inputs.ts";

/** With no anchor, `now` names the one block this turn changed whose text after the turn holds it. */
export interface ClaimedChangeByText extends Omit<ClaimedChange, "anchor"> {
  readonly anchor?: string;
}
export interface FinishInputWithWrites extends Omit<FinishInput, "changes"> {
  readonly changes?: readonly ClaimedChangeByText[];
}

export const ClaimedChangeByTextSchema: Schema<ClaimedChangeByText> = z.strictObject({
  doc: opt(z.string()),
  anchor: opt(z.string()),
  now: z.string(),
  summary: z.string(),
});
export const FinishInputWithWritesSchema: Schema<FinishInputWithWrites> = z.strictObject({
  outcome: z.enum(["edited", "no_change", "asked", "declined"]),
  changes: opt(z.array(ClaimedChangeByTextSchema)),
  notDone: opt(z.array(ClaimedGapSchema)),
  unverified: opt(z.array(z.string())),
  why: opt(z.string()),
  question: opt(ClaimedQuestionSchema),
  text: opt(z.string()),
});
