// A font of the machine put into a PDF for the letters it draws there and no others. Each letter gets the next number,
// and that number is its code in the page's content (Identity-H), its CID, and its glyph's number in the embedded part:
// no reader's way from a code to a glyph can end at another letter, or at none. Its widths and its map back to text go
// by the same number.
import { zlibSync } from "fflate";
import type { ObjRef } from "@agentic-office/types";
import type { DrawFont } from "../fill/fonts.ts";
import { pdfArray, pdfDict, pdfLatin1, pdfName, pdfNum, pdfRef, pdfStream, type PdfValue } from "../objects/index.ts";
import { latin1Bytes } from "../objects/syntax.ts";
import { cffPart } from "./cff.ts";
import { namesOf, styleOf, type FaceStyle, type Sfnt } from "./sfnt.ts";
import { trueTypePart } from "./truetype.ts";

/** The flags of a font descriptor (ISO 32000-1 table 123): its letters are found by their numbers alone, so symbolic. */
const [FIXED, SERIF, SYMBOLIC, ITALIC] = [1, 2, 4, 64];
const MOST = 0xfffe;

const hex = (n: number): string => n.toString(16).toUpperCase().padStart(4, "0");
const utf16 = (ch: string): string => Array.from({ length: ch.length }, (_, k) => hex(ch.charCodeAt(k))).join("");

/** Six letters that name a part of a font by what it holds (ISO 32000-1 9.6.4). */
function tagOf(text: string): string {
  let h = 0x811c9dc5;
  for (const c of text) h = Math.imul(h ^ (c.codePointAt(0) ?? 0), 0x01000193) >>> 0;
  return Array.from({ length: 6 }, (_, k) => String.fromCharCode(65 + (Math.floor(h / 26 ** k) % 26))).join("");
}

/** The map of the part's codes to their characters (ISO 32000-1 9.10.3), a hundred a block as PostScript allows. */
function toUnicode(letters: readonly string[]): Uint8Array {
  const lines = letters.map((ch, k) => `<${hex(k + 1)}> <${utf16(ch)}>`);
  const blocks = Array.from({ length: Math.ceil(lines.length / 100) }, (_, k) => {
    const some = lines.slice(100 * k, 100 * k + 100);
    return `${some.length} beginbfchar\n${some.join("\n")}\nendbfchar\n`;
  });
  return latin1Bytes(
    [
      "/CIDInit /ProcSet findresource begin\n12 dict begin\nbegincmap\n",
      "/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def\n",
      "/CMapName /Adobe-Identity-UCS def\n/CMapType 2 def\n1 begincodespacerange\n<0000> <FFFF>\nendcodespacerange\n",
      ...blocks,
      "endcmap\nCMapName currentdict /CMap defineresource pop\nend\nend\n",
    ].join(""),
  );
}

const flate = (dict: readonly (readonly [string, PdfValue])[], data: Uint8Array): PdfValue =>
  pdfStream([...dict, ["Filter", pdfName("FlateDecode")]], zlibSync(data, { level: 9 }));

/** A font of the machine as letters are set in it: a drawn font, whose object is written once its letters are known. */
export class PartFont implements DrawFont {
  readonly name = "AOFace";
  readonly entry: PdfValue;
  readonly baseFont: string;
  readonly twoByte = true;
  readonly ascent: number;
  readonly descent: number;
  readonly style: FaceStyle;
  readonly family: string;
  /** Every name the font gives itself. */
  readonly names: readonly string[];
  private readonly font: Sfnt;
  /** The letters set, each letter's code its place among them, from 1. */
  private readonly letters: string[] = [];
  private readonly codes = new Map<string, number>();
  /** `ref`: the object the font will be. */
  constructor(font: Sfnt, ref: ObjRef) {
    this.font = font;
    this.entry = pdfRef(ref);
    const names = namesOf(font.table("name"));
    [this.family, this.names] = [names.family, names.all];
    this.baseFont = names.postscript;
    this.style = styleOf(font.table("OS/2"), font.table("post"));
    const { ascent, descent } = font.measures();
    [this.ascent, this.descent] = [ascent, descent];
  }

  private glyph(ch: string): number {
    return this.font.glyphOf(ch.codePointAt(0) ?? 0);
  }
  private codeOf(ch: string): number | null {
    const had = this.codes.get(ch);
    if (had !== undefined) return had;
    if (this.glyph(ch) === 0 || this.letters.length >= MOST) return null;
    const code = this.letters.push(ch);
    this.codes.set(ch, code);
    return code;
  }
  encode(text: string): { codes: number[]; missing: string[] } {
    const read = [...text].map((ch) => [ch, this.codeOf(ch)] as const);
    return { codes: read.flatMap(([, c]) => c ?? []), missing: read.flatMap(([ch, c]) => (c === null ? [ch] : [])) };
  }
  width(code: number): number {
    const ch = this.letters[code - 1];
    return ch === undefined ? 0 : this.advance(ch);
  }
  char(code: number): string | null {
    return this.letters[code - 1] ?? null;
  }
  private advance(ch: string): number {
    return Math.round((this.font.advance(this.glyph(ch)).width * 1e5) / this.font.unitsPerEm) / 100;
  }

  /** The font's objects: `next` gives each its number; the first value is the font itself. Null where no part can be made. */
  written(next: (value: PdfValue) => ObjRef): PdfValue | null {
    const { letters } = this;
    const glyphs = [0, ...letters.map((ch) => this.glyph(ch))];
    const name = `${tagOf(this.baseFont + letters.join(""))}+${this.baseFont}`;
    const cff = this.font.outlines === "cff";
    const program = cff ? cffPart(this.font.table("CFF ").data, glyphs, name) : trueTypePart(this.font, glyphs);
    if (program === null) return null;
    const file = next(
      flate(cff ? [["Subtype", pdfName("CIDFontType0C")]] : [["Length1", pdfNum(program.length)]], program),
    );
    // Which CIDs the part holds, all it has: PDF/A-1 asks for it (ISO 19005-1 6.3.5).
    const held = next(flate([], Uint8Array.from({ length: (letters.length >> 3) + 1 }, (_, k) => {
      const bits = Math.min(8, letters.length + 1 - 8 * k);
      return (0xff << (8 - bits)) & 0xff;
    })));
    const { box, ascent, descent, capital, angle } = this.font.measures();
    const flags = SYMBOLIC | (this.style.fixed ? FIXED : 0) | (this.style.serif ? SERIF : 0) | (this.style.italic ? ITALIC : 0);
    const descriptor = next(
      pdfDict([
        ["Type", pdfName("FontDescriptor")],
        ["FontName", pdfName(name)],
        ["Flags", pdfNum(flags)],
        ["FontBBox", pdfArray(box.map(pdfNum))],
        ["ItalicAngle", pdfNum(angle)],
        ["Ascent", pdfNum(ascent)],
        ["Descent", pdfNum(descent)],
        ["CapHeight", pdfNum(capital)],
        ["StemV", pdfNum(this.style.weight >= 600 ? 140 : 80)],
        [cff ? "FontFile3" : "FontFile2", pdfRef(file)],
        ["CIDSet", pdfRef(held)],
      ]),
    );
    const own = next(
      pdfDict([
        ["Type", pdfName("Font")],
        ["Subtype", pdfName(cff ? "CIDFontType0" : "CIDFontType2")],
        ["BaseFont", pdfName(name)],
        ["CIDSystemInfo", pdfDict([["Registry", pdfLatin1("Adobe")], ["Ordering", pdfLatin1("Identity")], ["Supplement", pdfNum(0)]])],
        ["FontDescriptor", pdfRef(descriptor)],
        ["DW", pdfNum(1000)],
        ["W", pdfArray([pdfNum(1), pdfArray(letters.map((ch) => pdfNum(this.advance(ch))))])],
        ...(cff ? [] : [["CIDToGIDMap", pdfName("Identity")] as const]),
      ]),
    );
    const map = next(flate([], toUnicode(letters)));
    return pdfDict([
      ["Type", pdfName("Font")],
      ["Subtype", pdfName("Type0")],
      ["BaseFont", pdfName(name)],
      ["Encoding", pdfName("Identity-H")],
      ["DescendantFonts", pdfArray([pdfRef(own)])],
      ["ToUnicode", pdfRef(map)],
    ]);
  }
}
