// A drawn page of texts, each in a font of a name given, as LibreOffice's PDF names the faces it drew with.
import { pdfBytes, stream } from "./pdf-bytes.ts";

/** One page that prints each text on a line of its own, top down, in the font named with it. */
export function facedPdf(texts: readonly (readonly [font: string, text: string])[]): Uint8Array {
  const fonts = [...new Set(texts.map(([font]) => font))];
  const named = fonts.map((_, i) => `/F${i} ${5 + i} 0 R`).join(" ");
  const drawn = texts
    .map(([font, text], i) => `BT /F${fonts.indexOf(font)} 12 Tf 72 ${700 - i * 20} Td (${text}) Tj ET`)
    .join("\n");
  return pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << ${named} >> >> >>`,
    stream("", drawn),
    ...fonts.map((f) => `<< /Type /Font /Subtype /Type1 /BaseFont /${f} /Encoding /WinAnsiEncoding >>`),
  ]);
}
