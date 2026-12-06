// doc.edit's entry in the engine's table: its schemas.
import type { ToolManifest } from "@agentic-office/tools";
import { WriteResultSchema, type WriteResult } from "../receipt.ts";
import { EditInputSchema, type EditInput } from "./inputs.ts";
import { engineTool } from "./common.ts";

export const docEdit: ToolManifest<EditInput, WriteResult> = engineTool<EditInput, WriteResult>({
  name: "doc.edit",
  input: EditInputSchema,
  output: WriteResultSchema,
  risk: "write",
  returnsFacts: false,
});
