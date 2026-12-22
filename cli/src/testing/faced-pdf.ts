// A drawn page of texts, each in a font of a name given, as LibreOffice's PDF names the faces it drew with.
import { packFace } from "@agentic-office/service/core/fit";
import { pdfBytes, stream } from "./pdf-bytes.ts";

/** The widths of codes 32 to 126, per 1,000 em: a clone's own in the table of measured faces, else 600 each. */
function widthsOf(font: string, share: number): string {
  const family = font.replace(/^[A-Z]{6}\+|-\w+$/gu, "").replace(/([a-z])([A-Z])/gu, "$1 $2");
  const face = packFace(family, /Bold/u.test(font), /Italic/u.test(font))?.metrics;
  const width = (code: number): number =>
    face === undefined ? 600 : (1000 * (face.advance(code) ?? 0)) / face.unitsPerEm;
  return Array.from({ length: 95 }, (_, k) => Math.round(share * width(32 + k))).join(" ");
}

/** A text and the font it is drawn in. */
export type Faced = readonly [font: string, text: string];

/**
 * One page that prints each text on a line of its own, top down, in the font named with it, whose characters are as
 * wide as the clone of that name, or `share` of it.
 */
export const facedPdf = (texts: readonly Faced[], share = 1): Uint8Array => facedPages([texts], share);

/** The same, a page for each list of texts. */
export function facedPages(pages: readonly (readonly Faced[])[], share = 1): Uint8Array {
  const fonts = [...new Set(pages.flat().map(([font]) => font))];
  const named = fonts.map((_, i) => `/F${i} ${3 + 2 * pages.length + i} 0 R`).join(" ");
  const drawn = (texts: readonly Faced[]): string =>
    texts
      .map(([font, text], i) => `BT /F${fonts.indexOf(font)} 12 Tf 72 ${700 - i * 20} Td (${text}) Tj ET`)
      .join("\n");
  return pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    `<< /Type /Pages /Kids [${pages.map((_, i) => `${3 + 2 * i} 0 R`).join(" ")}] /Count ${pages.length} >>`,
    ...pages.flatMap((texts, i) => [
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents ${4 + 2 * i} 0 R /Resources << /Font << ${named} >> >> >>`,
      stream("", drawn(texts)),
    ]),
    ...fonts.map(
      (f) =>
        `<< /Type /Font /Subtype /TrueType /BaseFont /${f} /Encoding /WinAnsiEncoding /FirstChar 32 /LastChar 126 /Widths [${widthsOf(f, share)}] >>`,
    ),
  ]);
}
