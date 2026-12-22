// A PDF whose words a script put in with a cut down font: the page calls each letter by its glyph's place, and the
// font's own list numbers its letters from `numbered`. Where that is 1 the two are one. Test code only.
import { madeFont } from "./made-font.ts";
import { pdfBytes, stream } from "./pdf-bytes.ts";

const hex = (n: number): string => n.toString(16).padStart(4, "0");

/** One page, "Tandem yard" in Helvetica over each line of `lines` in the cut font. `called`: its letters are each one call of a subroutine. */
export function cutFontPdf(lines: readonly string[], numbered: number, called = false): Uint8Array {
  const letters = [...new Set([...lines.join(""), " "])].sort((a, b) => a.charCodeAt(0) - b.charCodeAt(0));
  const codes = (line: string): string => [...line].map((c) => hex(letters.indexOf(c) + 1)).join("");
  const program = Buffer.from(madeFont({ family: "Stall Song", letters: letters.join(""), outlines: "cff", numbered, called })).toString("latin1");
  const map = letters.map((c, k) => `<${hex(k + 1)}> <${hex(c.charCodeAt(0))}>`);
  const cmap = [
    "/CIDInit /ProcSet findresource begin 12 dict begin begincmap /CMapName /Made def /CMapType 2 def",
    `1 begincodespacerange <0000> <FFFF> endcodespacerange ${map.length} beginbfchar ${map.join(" ")} endbfchar`,
    "endcmap end end",
  ].join("\n");
  const [kind, page] = ["/Sub#74ype", "BT /F1 20 Tf 72 712 Td (Tandem yard) Tj ET"];
  return pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R /F2 6 0 R >> >> >>",
    stream("", [page, ...lines.map((l, k) => `BT /F2 14 Tf 72 ${670 - 26 * k} Td <${codes(l)}> Tj ET`)].join("\n")),
    `<< /Type /Font ${kind} /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>`,
    `<< /Type /Font ${kind} /Type0 /BaseFont /ABCDEF+StallSong /Encoding /Identity-H /DescendantFonts [7 0 R] /ToUnicode 10 0 R >>`,
    `<< /Type /Font ${kind} /CIDFontType0 /BaseFont /ABCDEF+StallSong /CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> /DW 1000 /FontDescriptor 8 0 R >>`,
    "<< /Type /FontDescriptor /FontName /ABCDEF+StallSong /Flags 4 /FontBBox [0 -120 1000 880] /ItalicAngle 0 /Ascent 880 /Descent -120 /CapHeight 700 /StemV 80 /FontFile3 9 0 R >>",
    stream(`${kind} /OpenType`, program),
    stream("", cmap),
  ]);
}
