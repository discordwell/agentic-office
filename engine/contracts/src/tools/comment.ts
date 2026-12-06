// doc.comment's entry in the engine's table: its schemas.
import type { ToolManifest } from "@agentic-office/tools";
import { WriteResultSchema, type WriteResult } from "../receipt.ts";
import { CommentInputSchema, type CommentInput } from "./inputs.ts";
import { engineTool } from "./common.ts";

export const docComment: ToolManifest<CommentInput, WriteResult> = engineTool<
  CommentInput,
  WriteResult
>({
  name: "doc.comment",
  input: CommentInputSchema,
  output: WriteResultSchema,
  risk: "write",
  returnsFacts: false,
});
