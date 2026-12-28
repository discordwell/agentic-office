// A workbook's bytes opened, or why they are not.
import type { OpenDocument, PackageRefusal } from "@agentic-office/contracts";
import { atOnce, inTurns, type Steps } from "@agentic-office/contracts/turns";
import { DEFAULT_LIMITS, openSteps } from "@agentic-office/service/core";
import { workbookSteps, type WorkbookModel } from "@agentic-office/service/core/sml";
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
export const bookIn = (bytes: Uint8Array): Opened & { readonly file: OpenFile } => bookOf(openFile(bytes), atOnce);

/** As bookIn, opened in steps where it is not held. */
export async function bookReady(bytes: Uint8Array): Promise<Opened & { readonly file: OpenFile }> {
  const file = openFile(bytes);
  if (file.has("workbook")) return bookOf(file, atOnce);
  const read = await inTurns(openedNow(file.bytes));
  return bookOf(file, () => read);
}

function bookOf(file: OpenFile, run: (steps: Steps<Opened>) => Opened): Opened & { readonly file: OpenFile } {
  const opened = file.held("workbook", () => {
    const read = run(openedNow(file.bytes));
    if (read.ok) file.weight += read.book.model.sheets.reduce((n, s) => n + s.cells.count, 0) * CELL_BYTES;
    return read;
  });
  return { ...opened, file };
}

function* openedNow(bytes: Uint8Array): Steps<Opened> {
  const refused = (code: string, said: string): Opened => ({ ok: false, refused: { edit: null, code, said } });
  const opened = yield* openSteps(bytes, DEFAULT_LIMITS, ["spreadsheet"]);
  const read = opened.ok ? yield* workbookSteps(opened.doc) : opened;
  if (opened.ok && read.ok) return { ok: true, book: { doc: opened.doc, model: read.model } };
  const { reason, detail } = read.ok ? { reason: "unsupported_main_part", detail: "" } as const : read.refusal;
  const why = WHY[reason];
  return why === undefined ? refused("file_unreadable", `The file does not read as a workbook: ${detail}.`) : refused(...why);
}
