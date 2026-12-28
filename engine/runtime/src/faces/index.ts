// The typefaces that come with the package, for letters that a PDF's own have not: Liberation Sans in its four styles
// (pdfjs-dist's standard_fonts), with the letters of Europe, Greek and Cyrillic. Nothing of the machine's is looked at.
import { readFileSync } from "node:fs";
import { Sfnt } from "@agentic-office/service/core/pdf/face";
import type { MachineFonts, Style } from "@agentic-office/service/core/pdf/print";

const fileOf = ({ bold, italic }: Style): string => (bold ? (italic ? "BoldItalic" : "Bold") : italic ? "Italic" : "Regular");

export function packageFaces(): MachineFonts {
  const folder = new URL("standard_fonts/", import.meta.resolve("pdfjs-dist/package.json"));
  const read = new Map<string, Sfnt>();
  return {
    face({ families, style, text }) {
      // Asked by a name first, then for any that has the letters.
      if (families.length > 0) return null;
      const name = fileOf(style);
      const face = read.get(name) ?? new Sfnt(new Uint8Array(readFileSync(new URL(`LiberationSans-${name}.ttf`, folder))), 0);
      read.set(name, face);
      return [...text].every((ch) => face.glyphOf(ch.codePointAt(0) ?? 0) !== 0) ? face : null;
    },
  };
}
