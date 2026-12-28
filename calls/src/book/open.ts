// A workbook's bytes opened, or why they are not.
import type { OpenDocument, PackageRefusal } from "@agentic-office/contracts";
import { DEFAULT_LIMITS, openedAs, openPackage } from "@agentic-office/service/core";
import { readWorkbook, type WorkbookModel } from "@agentic-office/service/core/sml";
import { openFile, type OpenFile } from "../open.ts";
import type { Refusal } from "../types.ts";

export interface Book {
  readonly doc: OpenDocument;
  readonly model: WorkbookModel;
}
/** What a cell of a workbook takes in memory, about, once it is read. */
const CELL_BYTES = 500;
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

/** A file's workbook, read once for as long as the file is held. */
export function bookIn(bytes: Uint8Array): Opened & { readonly file: OpenFile } {
  const file = openFile(bytes);
  const opened = file.held("workbook", () => {
    const read = openedNow(file.bytes, openedAs(bytes));
    if (read.ok) file.weight += read.book.model.sheets.reduce((n, s) => n + s.cells.count, 0) * CELL_BYTES;
    return read;
  });
  return { ...opened, file };
}

/** `doc`: what the bytes were opened as when a save that wrote them was checked. */
function openedNow(bytes: Uint8Array, doc: OpenDocument | undefined): Opened {
  const refused = (code: string, said: string): Opened => ({ ok: false, refused: { edit: null, code, said } });
  const opened = doc === undefined ? openPackage(bytes, DEFAULT_LIMITS, ["spreadsheet"]) : { ok: true as const, doc };
  const read = opened.ok ? readWorkbook(opened.doc) : opened;
  if (opened.ok && read.ok) return { ok: true, book: { doc: opened.doc, model: read.model } };
  const { reason, detail } = read.ok ? { reason: "unsupported_main_part", detail: "" } as const : read.refusal;
  const why = WHY[reason];
  return why === undefined ? refused("file_unreadable", `The file does not read as a workbook: ${detail}.`) : refused(...why);
}
