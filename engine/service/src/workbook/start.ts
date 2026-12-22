// A new workbook to write into: the core's starter with a sheet for each name, and an edit of it put in place.
import type { OpenDocument } from "@agentic-office/contracts";
import { DEFAULT_LIMITS, openPackage, replaceParts, type PartEdit } from "../core/opc/index.ts";
import { renamedBook } from "../core/sheet-ops/tabs/book.ts";
import { addSheetEdits } from "../core/sheet-write/index.ts";
import { readWorkbook, type WorkbookModel } from "../core/sml/index.ts";
import { xlsxStarter } from "../core/starters/xlsx.ts";

/** Excel's grid (ECMA-376 Part 1). */
export const MAX_ROWS = 1_048_576;
export const MAX_COLS = 16_384;

export function model(doc: OpenDocument): WorkbookModel {
  const read = readWorkbook(doc);
  if (!read.ok) throw new RangeError(`the starter does not read: ${read.refusal.detail}`);
  return read.model;
}

export function replaced(doc: OpenDocument, edits: readonly PartEdit[]): OpenDocument {
  const next = replaceParts(doc, edits);
  if (!next.ok) throw new RangeError(`the starter does not take an edit: ${next.refusal.detail}`);
  return next.doc;
}

/** The starter with one worksheet per name, in order. */
export function withSheets(names: readonly string[]): OpenDocument {
  const opened = openPackage(xlsxStarter(), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new RangeError(`the starter does not open: ${opened.refusal.detail}`);
  let doc = opened.doc;
  let m = model(doc);
  const first = m.sheets[0];
  if (first !== undefined && names[0] !== undefined && first.name !== names[0])
    doc = replaced(doc, renamedBook(doc, m, first.key, names[0]));
  for (const name of names.slice(1)) {
    m = model(doc);
    const last = m.sheets.at(-1);
    doc = replaced(doc, addSheetEdits(doc, m, name, last?.key ?? null).edits);
  }
  return doc;
}
