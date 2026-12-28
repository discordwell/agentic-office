// A workbook's bytes opened, or why they are not.
import type { OpenDocument, PackageRefusal } from "@agentic-office/contracts";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { readWorkbook, type WorkbookModel } from "@agentic-office/service/core/sml";
import type { Refusal } from "../types.ts";

export interface Book {
  readonly doc: OpenDocument;
  readonly model: WorkbookModel;
}
export type Opened =
  | { readonly ok: true; readonly book: Book }
  | { readonly ok: false; readonly refused: Refusal };

const WHY: Partial<Record<PackageRefusal["reason"], readonly [code: string, said: string]>> = {
  encrypted: ["encrypted", "The file is encrypted: only its password opens it."],
  binary_workbook: [
    "format_not_served",
    "This is a binary workbook (.xlsb), which is not read here: saved in Excel as .xlsx or .xlsm it is.",
  ],
};

export function openedBook(bytes: Uint8Array): Opened {
  const refused = (code: string, said: string): Opened => ({ ok: false, refused: { edit: null, code, said } });
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["spreadsheet"]);
  const read = opened.ok ? readWorkbook(opened.doc) : opened;
  if (opened.ok && read.ok) return { ok: true, book: { doc: opened.doc, model: read.model } };
  const { reason, detail } = read.ok ? { reason: "unsupported_main_part", detail: "" } as const : read.refusal;
  const why = WHY[reason];
  return why === undefined ? refused("file_unreadable", `The file does not read as a workbook: ${detail}.`) : refused(...why);
}
