// doc.review's entry in the engine's table: its schemas. A decision is a review_revisions op through the session's
// one write path, so replay, idempotency, revert and rebase cover it.
import { z } from "zod";
import type { Schema, ToolManifest } from "@agentic-office/tools";
import { WriteResultSchema, type WriteResult } from "../receipt.ts";
import { ReviewInputSchema, type ReviewInput } from "./inputs.ts";
import { RevisionListSchema, type RevisionList } from "./outputs.ts";
import { engineTool } from "./common.ts";

export type ReviewOutput = RevisionList | WriteResult;
export const ReviewOutputSchema: Schema<ReviewOutput> = z.union([
  RevisionListSchema,
  WriteResultSchema,
]);

export const docReview: ToolManifest<ReviewInput, ReviewOutput> = engineTool<
  ReviewInput,
  ReviewOutput
>({
  name: "doc.review",
  input: ReviewInputSchema,
  output: ReviewOutputSchema,
  risk: "write",
  returnsFacts: false,
});
