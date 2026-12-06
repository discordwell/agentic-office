// doc.revert's entry in the engine's table: its schemas. The workbook's is sheet-tools.ts's.
import type { ToolManifest } from "@agentic-office/tools";
import { WriteResultSchema, type WriteResult } from "../receipt.ts";
import { RevertInputSchema, type RevertInput } from "./inputs.ts";
import { engineTool } from "./common.ts";

export const docRevert: ToolManifest<RevertInput, WriteResult> = engineTool<
  RevertInput,
  WriteResult
>({
  name: "doc.revert",
  input: RevertInputSchema,
  output: WriteResultSchema,
  risk: "write",
  returnsFacts: false,
});
