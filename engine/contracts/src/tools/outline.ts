// doc.outline's entry in the engine's table: its schemas.
import { z } from "zod";
import type { ToolManifest } from "@agentic-office/tools";
import { RefusedSchema, type Refused } from "../receipt.ts";
import { OutlineOutputSchema, type OutlineOutput } from "./outputs.ts";
import { OutlineInputSchema, type OutlineInput } from "./inputs.ts";
import { engineTool } from "./common.ts";

export const docOutline: ToolManifest<OutlineInput, OutlineOutput | Refused> = engineTool<
  OutlineInput,
  OutlineOutput | Refused
>({
  name: "doc.outline",
  input: OutlineInputSchema,
  output: z.union([OutlineOutputSchema, RefusedSchema]),
  risk: "read",
  returnsFacts: true,
});
