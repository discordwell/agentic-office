// A workbook as LibreOffice is handed it for a look at its pages: printed as the file sets it, by the copy its PDF is
// drawn from (sheet-copy.ts), so both show the values the file stores.
import { DEFAULT_LIMITS, openPackage } from "../core/opc/index.ts";
import { readWorkbook } from "../core/sml/index.ts";
import { sheetCopy } from "./sheet-copy.ts";
import { storedCells } from "./sheet-values.ts";

/** The copy, or `bytes` itself where nothing is to change or it does not open as a workbook. */
export function sheetLook(bytes: Uint8Array): Uint8Array {
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["spreadsheet"]);
  const read = opened.ok ? readWorkbook(opened.doc) : null;
  if (!opened.ok || read?.ok !== true) return bytes;
  const ask = { printing: null, fits: [], stored: storedCells(read.model), widths: new Map() };
  const copy = sheetCopy(opened.doc, read.model, ask, bytes);
  return typeof copy === "string" ? bytes : copy;
}
