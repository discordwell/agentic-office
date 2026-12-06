// doc.delete's entry in the engine's table: its schemas.
import type { ToolManifest } from "@agentic-office/tools";
import { WriteResultSchema, type WriteResult } from "../receipt.ts";
import { DeleteInputSchema, type DeleteInput } from "./inputs.ts";
import { engineTool } from "./common.ts";

export const docDelete: ToolManifest<DeleteInput, WriteResult> = engineTool<
  DeleteInput,
  WriteResult
>({
  name: "doc.delete",
  input: DeleteInputSchema,
  output: WriteResultSchema,
  risk: "write",
  returnsFacts: false,
});
