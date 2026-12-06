// doc.finish's entry in the engine's table: its schemas.
import type { ToolManifest } from "@agentic-office/tools";
import { FinishResultSchema, type FinishResult } from "../claim.ts";
import { FinishInputSchema, type FinishInput } from "./inputs.ts";
import { engineTool } from "./common.ts";

/** One fact, said once: every finish text and result that tells it imports this sentence. */
export const SAVED_ON_CLOSE =
  "Changes that pass the checks are saved when the turn closes, whether or not the claim is accepted.";

export const docFinish: ToolManifest<FinishInput, FinishResult> = engineTool<
  FinishInput,
  FinishResult
>({
  name: "doc.finish",
  input: FinishInputSchema,
  output: FinishResultSchema,
  risk: "write",
  returnsFacts: false,
});
