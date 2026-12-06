// doc.check's entry in the engine's table: its schemas. The workbook's is sheet-tools.ts's.
import { z } from "zod";
import type { ToolManifest } from "@agentic-office/tools";
import { CheckReportSchema, type CheckReport } from "../checks.ts";
import { RefusedSchema, type Refused } from "../receipt.ts";
import { CheckInputSchema, type CheckInput } from "./inputs.ts";
import { engineTool } from "./common.ts";

export const docCheck: ToolManifest<CheckInput, CheckReport | Refused> = engineTool<
  CheckInput,
  CheckReport | Refused
>({
  name: "doc.check",
  input: CheckInputSchema,
  output: z.union([CheckReportSchema, RefusedSchema]),
  risk: "read",
  returnsFacts: false,
});
