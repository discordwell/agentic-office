// A small PDF of some pages of text, for tests that ask what a print says.
import { pdfBytes, stream } from "./pdf-bytes.ts";

/** A PDF of a page a text, an empty one for "", with a bookmark to each page that `titles` names. */
export function pagesOf(texts: readonly string[], titles: readonly string[] = []): Uint8Array {
  const page = (i: number): number => 5 + 2 * i;
  const mark = (i: number): number => 5 + 2 * texts.length + i;
  return pdfBytes([
    `<< /Type /Catalog /Pages 2 0 R${titles.length > 0 ? " /Outlines 4 0 R" : ""} >>`,
    `<< /Type /Pages /Count ${texts.length} /Kids [${texts.map((_, i) => `${page(i)} 0 R`).join(" ")}] /MediaBox [0 0 612 792] /Resources << /Font << /F1 3 0 R >> >> >>`,
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica >>",
    titles.length === 0 ? "null" : `<< /Type /Outlines /First ${mark(0)} 0 R /Last ${mark(titles.length - 1)} 0 R /Count ${titles.length} >>`,
    ...texts.flatMap((t, i) => [`<< /Type /Page /Parent 2 0 R /Contents ${page(i) + 1} 0 R >>`, stream("", t === "" ? "" : `BT /F1 11 Tf 72 700 Td (${t}) Tj ET`)]),
    ...titles.map((t, i) => `<< /Title (${t}) /Parent 4 0 R /De#73t [${page(i)} 0 R /Fit]${i > 0 ? ` /Pr#65v ${mark(i - 1)} 0 R` : ""}${i < titles.length - 1 ? ` /Next ${mark(i + 1)} 0 R` : ""} >>`),
  ]);
}
