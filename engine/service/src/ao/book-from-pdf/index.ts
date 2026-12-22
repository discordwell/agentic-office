// @agentic-office/service/ao/book-from-pdf: a workbook's sheets read from a PDF's tables, for ao new --from. No
// renderer and no OCR: a table's cells are the ones the file's tags name, else the ones its rules box, else the ones
// its words' places show; each cell's words are a number or a date where they can be shown again as printed. What is
// not sure is said by its cell, never guessed.
import { PDF_ENCRYPTED_WORDS, type EngineDoc, type PdfEngine } from "@agentic-office/contracts";
import type { Entropy } from "@agentic-office/types";
import { mintPdfAnchors } from "../../core/anchors/index.ts";
import { readForm } from "../../core/pdf/form/index.ts";
import type { ObjectDoc } from "../../core/pdf/objects/index.ts";
import { openPdf, readPdf, type PdfModel } from "../../core/pdf/read/index.ts";
import type { EngineChar } from "../../core/pdf/read/lines.ts";
import { readStructTree } from "../../core/pdf/read/tagged.ts";
import { catalogOf, textAt } from "../../core/pdf/read/values.ts";
import { upright } from "../word-from-pdf/aslant.ts";
import { inReadingOrder } from "../word-from-pdf/direction.ts";
import { withValues } from "../word-from-pdf/fields.ts";
import { picturePages } from "../word-from-pdf/pictures.ts";
import { runningOf } from "../word-from-pdf/running.ts";
import { faceReader } from "../word-from-pdf/text.ts";
import { OCR_FIRST, pagesWords } from "../word-from-pdf/said.ts";
import { lostFrom } from "./count.ts";
import { foundTables } from "./found.ts";
import { bookSaid } from "./said.ts";
import { sheetsOf, type BookSheet } from "./sheets.ts";
import { bookFile } from "./write.ts";

export type { BookCell, BookSheet } from "./sheets.ts";

export type FromPdf =
  | { readonly ok: false; readonly why: string }
  | {
      readonly ok: true;
      readonly file: Uint8Array;
      readonly sheets: readonly BookSheet[];
      /** The receipt's lines. */
      readonly said: readonly string[];
      /** Every word of the tables is in the file or named. */
      readonly whole: boolean;
    };

/** Languages that write a comma before a fraction. */
const COMMA = /^(?:bg|cs|da|de|el|es|et|fi|fr|hr|hu|is|it|lt|lv|nb|nl|nn|no|pl|pt|ro|ru|sk|sl|sr|sv|tr|uk)\b/iu;

/** Why a PDF makes no workbook: no page of it has a table ao can read. */
function noTable(source: string, pages: number, scans: readonly number[], unread: readonly number[], words: boolean): string {
  const where = pages === 1 ? "on its one page" : `on any of its ${pages} pages`;
  if (scans.length === pages)
    return `${source} is ${pages === 1 ? "a picture of a page (a scan)" : "pictures of pages (scans)"}, and reading a table there needs OCR, which ao does not do. Nothing was made. ${OCR_FIRST}`;
  const near = unread.length === 0 ? "" : ` What is set as one on ${pagesWords(unread)} falls into no columns ao can tell.`;
  const scanned = scans.length === 0 ? "" : ` A table on ${pagesWords(scans)}, a scan, needs OCR first, which ao does not do.`;
  if (!words) return `${source} has no words ${where}, so no table ao can read: nothing was made.`;
  return `${source} has no table ao can read ${where}: nothing was made.${near}${scanned} For its words, make a Word file: ao new "${source.replace(/\.pdf$/iu, "")}.docx" --from "${source}".`;
}

async function bookOf(
  { doc, engine }: { readonly doc: ObjectDoc; readonly engine: EngineDoc },
  read: PdfModel,
  names: { readonly file: string; readonly source: string },
): Promise<FromPdf> {
  const { model } = inReadingOrder(withValues(read).model);
  const running = runningOf(model);
  const tree = readStructTree(doc);
  const chars: (readonly EngineChar[])[] = [];
  if (tree !== null) for (let k = 0; k < engine.pageCount; k++) chars.push(await engine.chars(k));
  const face = faceReader(model);
  const { tables, unread } = foundTables(model, running.lines, tree, chars, face);
  const { scans } = picturePages(model, running.lines);
  if (tables.length === 0) return { ok: false, why: noTable(names.source, model.pages.length, scans, unread.map((u) => u.page), model.pages.some((p) => p.lines.length > 0)) };
  const sheets = sheetsOf(tables, model.pages, face, COMMA.test(textAt(doc, catalogOf(doc), "Lang") ?? ""));
  const file = bookFile(sheets, model);
  const lost = lostFrom(tables, sheets, file);
  return { ok: true, file, sheets, said: bookSaid({ ...names, pdf: model, tables, sheets, unread, scans, lost }), whole: lost.length === 0 };
}

/** A PDF's bytes made a workbook of its tables; a PDF that will not open says why, as ao open does. */
export async function bookFromPdfBytes(
  bytes: Uint8Array,
  engine: PdfEngine,
  entropy: Entropy,
  names: { readonly file: string; readonly source: string },
): Promise<FromPdf> {
  const opened = await openPdf(bytes, engine);
  if (!opened.ok) {
    const r = opened.refusal;
    const why = r.reason === "encrypted" ? `is encrypted, and ${PDF_ENCRYPTED_WORDS[r.case]}` : `cannot be read as a PDF (${r.reason.replace("_", " ")}: ${r.detail})`;
    return { ok: false, why: `${names.source} ${why}: nothing was made.` };
  }
  try {
    const { engine: pages } = await upright(opened.engine);
    const model = await readPdf({ ...opened, engine: pages }, { anchors: mintPdfAnchors(entropy), form: readForm });
    return await bookOf({ doc: opened.doc, engine: pages }, model, names);
  } finally {
    opened.engine.close();
  }
}
