// A page with nothing on it, as a one-page file of its own that the page writer takes it from like any other's.
import { openObjects, pdfArray, pdfDict, pdfName, pdfNum, pdfRef, wholeFile, type PdfValue } from "../objects/index.ts";
import type { ObjRef } from "@agentic-office/types";
import type { PagesSource } from "./slots.ts";

const CATALOG = "1 0 R" as ObjRef;
const TREE = "2 0 R" as ObjRef;
const PAGE = "3 0 R" as ObjRef;

/** A blank page `w` by `h` points; of the oldest version, so the file it joins keeps its own. */
export async function blankSource(w: number, h: number): Promise<PagesSource> {
  const placed = (num: number, value: PdfValue) => ({ num, gen: 0, value });
  const bytes = wholeFile(
    Uint8Array.from("%PDF-1.0", (c) => c.charCodeAt(0)),
    [
      placed(1, pdfDict([["Type", pdfName("Catalog")], ["Pages", pdfRef(TREE)]])),
      placed(2, pdfDict([["Type", pdfName("Pages")], ["Kids", pdfArray([pdfRef(PAGE)])], ["Count", pdfNum(1)]])),
      placed(
        3,
        pdfDict([
          ["Type", pdfName("Page")],
          ["Parent", pdfRef(TREE)],
          ["MediaBox", pdfArray([0, 0, w, h].map(pdfNum))],
          ["Resources", pdfDict([])],
        ]),
      ),
    ],
    [["Root", pdfRef(CATALOG)]],
  );
  const opened = await openObjects(bytes);
  if (!opened.ok) throw new Error(`a blank page does not open: ${opened.refusal.reason}`);
  return { name: "", doc: opened.doc, blank: true };
}
