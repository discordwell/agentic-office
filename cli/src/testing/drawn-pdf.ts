// PDFs drawn by hand for ao's tests, as a small program that writes its own page content does: each page's words set at
// their places in PostScript's base fonts, F Helvetica, B its bold face, I its slanted one and S the sign font Symbol, or in U, a font of
// any character, each half as wide as it is high, a space three tenths of it, a stop a quarter; with rules, boxes and pictures drawn as given, and no tags, marks or
// bookmarks.
import { pdfBytes, stream } from "./pdf-bytes.ts";

/** A line of words at `x`, its baseline `down` points from the top of a page `high` points high. */
export const words = (x: number, down: number, text: string, face = "F 10", high = 792): string =>
  `BT /${face} Tf ${x} ${high - down} Td (${text.replace(/[()\\]/gu, "\\$&")}) Tj ET`;

/** Words turned `degrees` from the page's lines, starting at `x`, `down` points from its top. */
export function turned(x: number, down: number, degrees: number, text: string, face = "F 10", high = 792): string {
  const [c, s] = [Math.cos((degrees * Math.PI) / 180), Math.sin((degrees * Math.PI) / 180)].map((v) => v.toFixed(5));
  return `BT /${face} Tf ${c} ${s} ${s?.startsWith("-") ? s.slice(1) : `-${s}`} ${c} ${x} ${high - down} Tm (${text}) Tj ET`;
}

const hex = (text: string): string => [...text].map((c) => c.charCodeAt(0).toString(16).padStart(4, "0")).join("");

/** How wide U's font sets a text, in points. */
export const widthInAny = (text: string, size = 11): number =>
  [...text].reduce((w, c) => w + size * (c === " " ? 0.3 : /[(),.:;\u060c]/u.test(c) ? 0.25 : 0.5), 0);

/**
 * A line read from the right, its first piece ending at `right`: each piece to the left of the one before, one of
 * Hebrew or Arabic drawn letter by letter to the left, any other (a number, an English word) as it stands.
 */
export function fromRight(right: number, down: number, pieces: readonly string[], size = 11, high = 792): string {
  let x = right;
  const set = (text: string): string => {
    x -= widthInAny(text, size);
    return `BT /U ${size} Tf ${x} ${high - down} Td <${hex(text)}> Tj ET`;
  };
  return pieces.flatMap((p) => (/[\u0590-\u06ff]/u.test(p) ? [...p].map(set) : [set(p)])).join("\n");
}

/** Words from the left in the font of any character. */
export const inAny = (x: number, down: number, text: string, size = 11, high = 792): string =>
  `BT /U ${size} Tf ${x} ${high - down} Td <${hex(text)}> Tj ET`;

/** A paragraph's lines from the left margin, the first `down` points from the top, each but the last spread to one width. */
export const justified = (down: number, lines: readonly string[], wide = 260): string[] =>
  lines.flatMap((line, k) => {
    const parts = line.split(" ");
    const letters = parts.reduce((w, p) => w + widthInAny(p), 0);
    const gap = k === lines.length - 1 ? widthInAny(" ") : (wide - letters) / (parts.length - 1);
    let x = 72;
    return parts.map((p) => {
      const at = x;
      x += widthInAny(p) + gap;
      return inAny(at, down + 14 * k, p);
    });
  });

/** A line from one point to another, each from the page's top left corner. */
export const rule = (x0: number, y0: number, x1: number, y1: number, grey = 0, high = 792): string =>
  `q 0.5 w ${grey} G ${x0} ${high - y0} m ${x1} ${high - y1} l S Q`;

/** A grey picture over a part of the page, its corners from the page's top left. */
export const picture = (x0: number, y0: number, x1: number, y1: number, high = 792): string =>
  `q ${x1 - x0} 0 0 ${y1 - y0} ${x0} ${high - y1} cm BI /W 1 /H 1 /CS /G /BPC 8 ID a EI Q`;

const base = (name: string, encoding: string): string =>
  `<< /Type /Font /Sub#74ype /Type1 /BaseFont /${name}${encoding} >>`;

/** The object number of a drawn PDF's page, from 1. */
export const pageObject = (page: number): number => 2 + page;

/** A PDF of `pages`, each its content's operators, on Letter paper or `box`; `structure`: its tags' root, a dictionary (tagged-pdf.ts). */
export function drawnPdf(pages: readonly (readonly string[])[], box: readonly [number, number] = [612, 792], structure = ""): Uint8Array {
  const n = pages.length;
  const fonts = `<< /F ${3 + 2 * n} 0 R /B ${4 + 2 * n} 0 R /S ${5 + 2 * n} 0 R /U ${6 + 2 * n} 0 R /I ${10 + 2 * n} 0 R >>`;
  return pdfBytes([
    `<< /Type /Catalog /Pages 2 0 R${structure === "" ? "" : ` /MarkInfo << /Marked true >> /StructTreeRoot ${11 + 2 * n} 0 R`} >>`,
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
    `<< /Type /Font /Sub#74ype /Type0 /BaseFont /Quoit /Encoding /Identity-H /DescendantFonts [${7 + 2 * n} 0 R] /ToUnicode ${9 + 2 * n} 0 R >>`,
    `<< /Type /Font /Sub#74ype /CIDFontType2 /BaseFont /Quoit /CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> /DW 500 /W [32 [300] 40 [250 250] 44 [250] 46 [250] 58 [250 250] 1548 [250]] /FontDescriptor ${8 + 2 * n} 0 R >>`,
    "<< /Type /FontDescriptor /FontName /Quoit /Flags 32 /FontBBox [0 -200 500 800] /ItalicAngle 0 /Ascent 800 /Descent -200 /CapHeight 700 /StemV 80 >>",
    stream(
      "",
      `/CIDInit /ProcSet findresource begin 12 dict begin begincmap /CMapName /U def /CMapType 2 def
1 begincodespacerange <0000> <FFFF> endcodespacerange
4 beginbfrange <0000> <00FF> <0000> <0500> <05FF> <0500> <0600> <06FF> <0600> <2000> <20FF> <2000> endbfrange
endcmap end end`,
    ),
    base("Helvetica-Oblique", " /Encoding /WinAnsiEncoding"),
    ...(structure === "" ? [] : [structure]),
  ]);
}
