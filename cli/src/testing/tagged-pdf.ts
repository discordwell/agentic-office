// A PDF drawn by hand whose tags name one table's cells, as a browser's or a word processor's do: what is drawn of a
// cell is marked as that cell's, on whichever pages it stands, and what is drawn of none is the page's own.
import { drawnPdf, pageObject } from "./drawn-pdf.ts";

/** What is drawn of a cell, by its row and column from 0. */
export interface OfCell {
  readonly row: number;
  readonly col: number;
  readonly ops: readonly string[];
}

/** A table's rows and columns, its first `head` rows headings; `caption`: what is drawn of its caption. */
export interface Tagged {
  readonly rows: number;
  readonly cols: number;
  readonly head: number;
  readonly caption?: readonly string[];
}

/** A PDF of `pages`, each what is drawn on it, the caption at the top of the first. */
export function taggedPdf({ rows, cols, head, caption = [] }: Tagged, pages: readonly (readonly (string | OfCell)[])[]): Uint8Array {
  const idOf = (row: number, col: number): number => 1 + row * cols + col;
  const marked = (type: string, id: number, ops: readonly string[]): string => `/${type} << /MCID ${id} >> BDC\n${ops.join("\n")}\nEMC`;
  const drawn = pages.map((page, k) => [
    ...(k === 0 && caption.length > 0 ? [marked("Caption", 0, caption)] : []),
    ...page.map((o) => (typeof o === "string" ? `/Artifact BMC\n${o}\nEMC` : marked("TD", idOf(o.row, o.col), o.ops))),
  ]);
  const on = (page: number, id: number): string => `<< /Type /MCR /Pg ${pageObject(page)} 0 R /MCID ${id} >>`;
  const element = (type: string, kids: readonly string[]): string => `<< /Type /StructElem /S /${type} /K [${kids.join(" ")}] >>`;
  const cell = (row: number, col: number): string => {
    const held = pages.flatMap((page, k) => (page.some((o) => typeof o !== "string" && o.row === row && o.col === col) ? [on(k + 1, idOf(row, col))] : []));
    return element(row < head ? "TH" : "TD", held);
  };
  const trs = Array.from({ length: rows }, (_, row) => element("TR", Array.from({ length: cols }, (_, col) => cell(row, col))));
  const table = element("Table", [...(caption.length > 0 ? [element("Caption", [on(1, 0)])] : []), ...trs]);
  return drawnPdf(drawn, [612, 792], `<< /Type /StructTreeRoot /K [${element("Document", [table])}] >>`);
}
