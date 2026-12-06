// doc.insert's entry in the engine's table: its schemas.
import type { ToolManifest } from "@agentic-office/tools";
import { WriteResultSchema, type WriteResult } from "../receipt.ts";
import { InsertInputSchema, type InsertInput } from "./inputs.ts";
import { engineTool } from "./common.ts";

export const docInsert: ToolManifest<InsertInput, WriteResult> = engineTool<
  InsertInput,
  WriteResult
>({
  name: "doc.insert",
  input: InsertInputSchema,
  output: WriteResultSchema,
  risk: "write",
  returnsFacts: false,
});
