// doc.read's entry in the engine's table: its schemas.
import { z } from "zod";
import type { ToolManifest } from "@agentic-office/tools";
import { RefusedSchema, type Refused } from "../receipt.ts";
import { ReadOutputSchema, type ReadOutput } from "./outputs.ts";
import { ReadInputSchema, type ReadInput } from "./inputs.ts";
import { engineTool } from "./common.ts";

export const docRead: ToolManifest<ReadInput, ReadOutput | Refused> = engineTool<
  ReadInput,
  ReadOutput | Refused
>({
  name: "doc.read",
  input: ReadInputSchema,
  output: z.union([ReadOutputSchema, RefusedSchema]),
  risk: "read",
  returnsFacts: true,
});
