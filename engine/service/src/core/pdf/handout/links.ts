// A slide page's links on the sheet of a handout: each stands over the same words as on the slide, at the size and
// place the slide has there. A web link opens its address; a link to another slide goes to where that slide stands on
// its sheet, and one to a slide the handout lacks goes with it.
import type { ObjRef } from "@agentic-office/types";
import { arrayOf, dictOf, nameOf, numOf, pdfArray, pdfDict, pdfNum, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import type { Copier } from "../pages/copy.ts";
import { destOf, destPage } from "../read/destinations.ts";
import { annotsOf } from "../pages/page.ts";
import { resolve, type PageNode } from "../read/index.ts";

/** Where a slide's drawing stands on its sheet: scaled, then moved. */
export interface OnSheet {
  readonly sx: number;
  readonly sy: number;
  readonly tx: number;
  readonly ty: number;
}

/** Points on the slide, x and y in turn, as points on the sheet; null where they are not numbers in pairs. */
function moved(doc: ObjectDoc, value: PdfValue | null | undefined, at: OnSheet): PdfValue | null {
  const points = (arrayOf(resolve(doc, value)) ?? []).map((v) => numOf(resolve(doc, v)));
  if (points.length < 4 || points.length % 2 === 1 || points.includes(null)) return null;
  return pdfArray(points.map((p, i) => pdfNum(i % 2 === 0 ? at.sx * (p ?? 0) + at.tx : at.sy * (p ?? 0) + at.ty)));
}

/** The keys a link keeps as they are: its look, its flags and the words that say what it opens. */
const KEPT = ["Type", "Subtype", "Border", "BS", "C", "F", "H", "Contents"] as const;

/** The links of a slide page as its sheet holds them; `goesTo` gives the place of another slide page. */
export function linksOn(
  doc: ObjectDoc,
  node: PageNode,
  at: OnSheet,
  goesTo: (page: ObjRef) => PdfValue | null,
  copy: Copier,
): PdfValue[] {
  return annotsOf(doc, node).flatMap((entry) => {
    const d = dictOf(resolve(doc, entry));
    if (d === null || nameOf(resolve(doc, d.get("Subtype"))) !== "Link") return [];
    const rect = moved(doc, d.get("Rect"), at);
    const page = destPage(destOf(doc, d));
    const dest = page === null ? null : goesTo(page);
    const action = page === null ? resolve(doc, d.get("A")) : null;
    if (rect === null || (dest === null && action === null)) return [];
    const quads = moved(doc, d.get("QuadPoints"), at);
    const kept = KEPT.flatMap((k) => {
      const v = d.get(k);
      return v === undefined ? [] : [[k, copy.value(v)] as const];
    });
    return [
      pdfDict([
        ...kept,
        ["Rect", rect],
        ...(quads === null ? [] : [["QuadPoints", quads] as const]),
        ...(dest !== null ? [["Dest", dest] as const] : action !== null ? [["A", copy.value(action)] as const] : []),
      ]),
    ];
  });
}
