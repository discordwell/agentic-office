// PDFs drawn by hand for ao's tests, as a small program that writes its own page content does: each page's words set at
// their places in PostScript's base fonts, F Helvetica, B its bold face and S the sign font Symbol, with rules, boxes and pictures
// drawn as given, and no tags, marks or bookmarks.
import { pdfBytes, stream } from "./pdf-bytes.ts";

/** A line of words at `x`, its baseline `down` points from the top of a page `high` points high. */
export const words = (x: number, down: number, text: string, face = "F 10", high = 792): string =>
  `BT /${face} Tf ${x} ${high - down} Td (${text.replace(/[()\\]/gu, "\\$&")}) Tj ET`;

/** A line from one point to another, each from the page's top left corner. */
export const rule = (x0: number, y0: number, x1: number, y1: number, grey = 0, high = 792): string =>
  `q 0.5 w ${grey} G ${x0} ${high - y0} m ${x1} ${high - y1} l S Q`;

const base = (name: string, encoding: string): string =>
  `<< /Type /Font /Sub#74ype /Type1 /BaseFont /${name}${encoding} >>`;

/** A PDF of `pages`, each its content's operators, on Letter paper or `box`. */
export function drawnPdf(pages: readonly (readonly string[])[], box: readonly [number, number] = [612, 792]): Uint8Array {
  const n = pages.length;
  const fonts = `<< /F ${3 + 2 * n} 0 R /B ${4 + 2 * n} 0 R /S ${5 + 2 * n} 0 R >>`;
  return pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    `<< /Type /Pages /Kids [${pages.map((_, k) => `${3 + k} 0 R`).join(" ")}] /Count ${n} >>`,
    ...pages.map(
      (_, k) =>
        `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${box.join(" ")}] /Contents ${3 + n + k} 0 R /Resources << /Font ${fonts} >> >>`,
    ),
    ...pages.map((ops) => stream("", ops.join("\n"))),
    base("Helvetica", " /Encoding /WinAnsiEncoding"),
    // Helvetica's bold face, its name's B written as the PDF's #42.
    base("Helvetica-#42old", " /Encoding /WinAnsiEncoding"),
    base("Symbol", ""),
  ]);
}
