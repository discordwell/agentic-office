// The nine workbook tools (sheet.chart) as the engine's table holds them, and the workbook forms of the shared
// doc.revert and doc.check, with the outputs a workbook session returns, which the host checks. No model reads them:
// ao's workbook folder is what the agent reads.
import { z } from "zod";
import { UnknownSchema, type Schema, type ToolManifest, type Unknown } from "@agentic-office/tools";
import { RefusedSchema, type Refused } from "../receipt.ts";
import { FindOutputSchema } from "../sheet/find.ts";
import { SheetProjectionSchema } from "../sheet/projection.ts";
import { SheetAppliedSchema, type SheetApplied } from "../sheet/receipt.ts";
import { SheetCheckReportSchema } from "../sheet/report.ts";
import { docCheck } from "./check.ts";
import { engineTool } from "./common.ts";
import { docRevert } from "./revert.ts";
import {
  SheetChartInputSchema,
  SheetDeleteInputSchema,
  SheetFillInputSchema,
  SheetFindInputSchema,
  SheetFormatInputSchema,
  SheetInsertInputSchema,
  SheetReadInputSchema,
  SheetSetInputSchema,
  SheetTabsInputSchema,
} from "./sheet-inputs.ts";

/** What a workbook write returns: exactly one of applied, refused or unknown. */
export type SheetWriteResult = SheetApplied | Refused | Unknown;
export const SheetWriteResultSchema: Schema<SheetWriteResult> = z.union([
  SheetAppliedSchema,
  RefusedSchema,
  UnknownSchema,
]);

const sheetTool = <I, O>(
  name: `sheet.${string}`,
  input: Schema<I>,
  output: Schema<O>,
  risk: "read" | "write",
): ToolManifest<I, O> =>
  engineTool<I, O>({ name, input, output, risk, returnsFacts: risk === "read" });

const read = z.union([SheetProjectionSchema, RefusedSchema]);
export const sheetRead: ToolManifest = sheetTool("sheet.read", SheetReadInputSchema, read, "read");
export const sheetFind: ToolManifest = sheetTool(
  "sheet.find",
  SheetFindInputSchema,
  z.union([FindOutputSchema, RefusedSchema]),
  "read",
);
const write = SheetWriteResultSchema;
export const sheetSet: ToolManifest = sheetTool("sheet.set", SheetSetInputSchema, write, "write");
export const sheetFill: ToolManifest = sheetTool(
  "sheet.fill",
  SheetFillInputSchema,
  write,
  "write",
);
export const sheetInsert: ToolManifest = sheetTool(
  "sheet.insert",
  SheetInsertInputSchema,
  write,
  "write",
);
export const sheetDelete: ToolManifest = sheetTool(
  "sheet.delete",
  SheetDeleteInputSchema,
  write,
  "write",
);
export const sheetFormat: ToolManifest = sheetTool(
  "sheet.format",
  SheetFormatInputSchema,
  write,
  "write",
);
export const sheetChart: ToolManifest = sheetTool(
  "sheet.chart",
  SheetChartInputSchema,
  write,
  "write",
);
export const sheetTabs: ToolManifest = sheetTool(
  "sheet.tabs",
  SheetTabsInputSchema,
  write,
  "write",
);

/** In this fixed order. */
export const SHEET_TOOLS: readonly ToolManifest[] = [
  sheetRead,
  sheetFind,
  sheetSet,
  sheetFill,
  sheetInsert,
  sheetDelete,
  sheetFormat,
  sheetChart,
  sheetTabs,
];

/** doc.revert in a workbook-only session: its result is a workbook write's. */
export const WORKBOOK_REVERT: ToolManifest = { ...docRevert, output: SheetWriteResultSchema };
/** doc.check in a workbook-only session: its report is the workbook's. */
export const WORKBOOK_CHECK: ToolManifest = {
  ...docCheck,
  output: z.union([SheetCheckReportSchema, RefusedSchema]),
};
