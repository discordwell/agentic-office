// The wire schemas two arms change: doc.edit's with `anchor` optional (T1, edit by text) and doc.finish's with a
// claimed change's `anchor` optional (T2, finish with the writes). Each stays one flat object at the root.
// Every other field is the control's.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import { opt } from "../schemas.ts";
import type { ClaimedChange, EditInput, EditItem, FinishInput } from "./inputs.ts";
import { ClaimedGapSchema, ClaimedQuestionSchema } from "./inputs.ts";

/** With no anchor, `expect` names the text: it must occur once in the document, as doc.search finds it. */
export interface EditItemByText extends Omit<EditItem, "anchor"> {
  readonly anchor?: string;
}
export interface EditInputByText extends Omit<EditInput, "edits"> {
  readonly edits: readonly EditItemByText[];
}
/** With no anchor, `now` names the one block this turn changed whose text after the turn holds it. */
export interface ClaimedChangeByText extends Omit<ClaimedChange, "anchor"> {
  readonly anchor?: string;
}
export interface FinishInputWithWrites extends Omit<FinishInput, "changes"> {
  readonly changes?: readonly ClaimedChangeByText[];
}

export const EditItemByTextSchema: Schema<EditItemByText> = z.strictObject({
  anchor: opt(z.string()),
  expect: z.string(),
  replace: z.string(),
  occurrence: opt(z.number().int().min(1)),
  exact: opt(z.boolean()),
});
export const EditInputByTextSchema: Schema<EditInputByText> = z.strictObject({
  doc: opt(z.string()),
  base: z.number().int().min(0),
  edits: z.array(EditItemByTextSchema),
  note: opt(z.string()),
});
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
