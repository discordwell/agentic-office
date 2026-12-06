// doc.create in a workbook session: the one create path with the workbook's starter, and its first read, each sheet
// with its used range as a read's map names it. A new workbook's writes are kept at once, as every workbook write is,
// so the kernel's direct mode for a made file changes nothing here.
import {
  CreateInputSchema,
  WORKBOOK_CREATES,
  type Refused,
  type SheetCreateOutput,
} from "@agentic-office/contracts";
import { formatA1, type CallId } from "@agentic-office/types";
import { xlsxStarter } from "../../core/starters/xlsx.ts";
import { makeFile } from "../create.ts";
import type { KernelState } from "../kernel/state.ts";
import type { SheetParts } from "./types.ts";

export async function createSheetOf(
  s: KernelState<SheetParts>,
  raw: unknown,
  call: CallId,
): Promise<SheetCreateOutput | Refused> {
  const doc = await makeFile(s, raw, call, WORKBOOK_CREATES, {
    schema: CreateInputSchema,
    bytes: () => xlsxStarter(),
  });
  if ("outcome" in doc) return doc;
  return {
    doc: doc.name,
    file: doc.file,
    format: "xlsx",
    draft: doc.draft,
    sheets: doc.state.model.sheets.map((sheet) => ({
      name: sheet.name,
      used: sheet.used === null ? "" : formatA1(sheet.used, null),
    })),
  };
}
