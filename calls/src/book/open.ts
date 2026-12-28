// A workbook's bytes opened, or why they are not.
import type { OpenDocument, PackageRefusal } from "@agentic-office/contracts";
import { atOnce, inTurns, type Steps } from "@agentic-office/contracts/turns";
import { besideSteps, DEFAULT_LIMITS, openSteps, ownSteps } from "@agentic-office/service/core";
import { rowsNotIn, workbookSteps, type WorkbookModel } from "@agentic-office/service/core/sml";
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

const KINDS = ["spreadsheet"] as const;
/** The most a file weighs of which nearly every row is another's. */
const KIN_SHARE = 0.5;

/** The workbook that a file was written from here, for as long as the file is held. */
const WRITTEN = new WeakMap<OpenFile, Book>();

/** Holds a file written here, made from `from`: who goes on with it has it read beside the workbook it was written from. */
export function written(bytes: Uint8Array, book: Book, from: OpenFile): void {
  WRITTEN.set(openFile(bytes, from), book);
}

type InFile = Opened & { readonly file: OpenFile };
/** A file's workbook, read once for as long as the file is held; `near`: one it was made from, or that, read before it. */
export const bookIn = (bytes: Uint8Array, near?: InFile): InFile => bookOf(openFile(bytes, near?.file), near, atOnce);

/** As bookIn, opened in steps where it is not held. */
export async function bookReady(bytes: Uint8Array, near?: InFile): Promise<InFile> {
  const file = openFile(bytes, near?.file);
  if (file.has("workbook")) return bookOf(file, near, atOnce);
  const read = await inTurns(openedNow(file, near));
  return bookOf(file, near, () => read);
}

function bookOf(file: OpenFile, near: InFile | undefined, run: (steps: Steps<Opened>) => Opened): InFile {
  const opened = file.held("workbook", () => {
    const read = run(openedNow(file, near));
    WRITTEN.delete(file);
    if (read.ok && near?.ok === true && near.file !== file && sharedIn(read.book.model, near.book.model) <= KIN_SHARE) file.family = {};
    if (read.ok) file.weight += read.book.model.sheets.reduce((n, s) => n + s.cells.count, 0) * CELL_BYTES;
    return read;
  });
  return { ...opened, file };
}

/** The share of a workbook's rows that are another's. */
function sharedIn(m: WorkbookModel, near: WorkbookModel): number {
  let [all, same] = [0, 0];
  for (const s of m.sheets) {
    const other = near.sheets.find((x) => x.key === s.key)?.cells;
    const rows = s.cells.rowNumbers().length;
    all += rows;
    if (other === undefined) continue;
    const apart = rowsNotIn(s.cells, other);
    same += rows - apart.length;
    for (const r of apart) {
      const own = s.cells.same(r);
      if (own !== undefined && own === other.same(r)) same++;
    }
  }
  return all === 0 ? 0 : same / all;
}

function* openedNow(file: OpenFile, near: InFile | undefined): Steps<Opened> {
  const refused = (code: string, said: string): Opened => ({ ok: false, refused: { edit: null, code, said } });
  const own = WRITTEN.get(file);
  const opened = own !== undefined ? yield* ownSteps(own.doc, DEFAULT_LIMITS) : near?.ok === true ? yield* besideSteps(file.bytes, DEFAULT_LIMITS, KINDS, near.book.doc) : yield* openSteps(file.bytes, DEFAULT_LIMITS, KINDS);
  const read = opened.ok ? yield* workbookSteps(opened.doc) : opened;
  if (opened.ok && read.ok) return { ok: true, book: { doc: opened.doc, model: read.model } };
  const { reason, detail } = read.ok ? { reason: "unsupported_main_part", detail: "" } as const : read.refusal;
  const why = WHY[reason];
  return why === undefined ? refused("file_unreadable", `The file does not read as a workbook: ${detail}.`) : refused(...why);
}
