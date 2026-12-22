// The font new letters are drawn in, and their codes in it. A font a file embeds is most often a part of one, which
// holds the letters the file prints and no others, whatever its encoding names: such a font draws the letters some
// page of the file draws with it. A font embedded whole, or one the viewer supplies, draws all its encoding names.
import type { DrawFont } from "../fill/fonts.ts";
import { arrayOf, nameOf, numOf, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { at, pageTree, resolve, type EngineChar } from "../read/index.ts";
import { drawnPage, type DrawnGlyph } from "./drawn.ts";

/** What tells two fonts of a file apart: the object that holds each, or the dictionary itself. */
const keyOf = (entry: PdfValue): unknown => (entry.t === "ref" ? entry.v : entry);

const SUBSET = /^[A-Z]{6}\+/u;

/**
 * Whether the font draws every letter its encoding names: one the viewer supplies, or one embedded with no mark of a
 * part, for a code it gives a width. One that lists widths and none for a code sets its letter on the next.
 */
function whole(doc: ObjectDoc, font: DrawFont, code: number): boolean {
  const own = resolve(doc, font.entry);
  const type = nameOf(at(doc, own, "Subtype"));
  if (type === "Type3" || SUBSET.test(font.baseFont)) return false;
  const holder = font.twoByte ? resolve(doc, (arrayOf(at(doc, own, "DescendantFonts")) ?? [])[0]) : own;
  const descriptor = at(doc, holder, "FontDescriptor");
  const held = ["FontFile", "FontFile2", "FontFile3"].some((k) => at(doc, descriptor, k) !== null);
  const widths = arrayOf(at(doc, own, "Widths"));
  if (!held && (font.twoByte || widths === null)) return true;
  return !font.twoByte && (numOf(resolve(doc, (widths ?? [])[code - (numOf(at(doc, own, "FirstChar")) ?? 0)])) ?? 0) > 0;
}

/** Whether a font's codes are read as ao writes them: of one byte, or of two that are its glyphs' own numbers. */
export function writable(doc: ObjectDoc, font: DrawFont): boolean {
  return !font.twoByte || /^Identity-H$/u.test(nameOf(at(doc, resolve(doc, font.entry), "Encoding")) ?? "");
}

export class Faces {
  private readonly doc: ObjectDoc;
  /** Per font, the code of each letter a page's characters show it draws. */
  private readonly seen = new Map<unknown, Map<string, number>>();
  /** Per font, the codes any page of the file draws; read when a letter first needs it. */
  private drawn: Map<unknown, Set<number>> | null = null;
  constructor(doc: ObjectDoc) {
    this.doc = doc;
  }

  /** Learns the letters of a page from the characters PDFium reads and the glyphs that draw them. */
  learn(chars: readonly EngineChar[], glyphs: readonly (readonly DrawnGlyph[])[]): void {
    const alone = new Map<DrawnGlyph, number>();
    for (const g of glyphs) if (g[0] !== undefined) alone.set(g[0], (alone.get(g[0]) ?? 0) + 1);
    glyphs.forEach(([g], i) => {
      const font = g?.show.state.font;
      const code = g === undefined ? undefined : g.show.glyphs[g.k]?.code;
      const ch = chars[i]?.ch;
      // A ligature draws two characters: its code is neither's.
      if (g === undefined || !font || code === undefined || ch === undefined || ch === "\u0002" || alone.get(g) !== 1) return;
      const key = keyOf(font.entry);
      const codes = this.seen.get(key) ?? new Map<string, number>();
      if (!codes.has(ch)) codes.set(ch, code);
      this.seen.set(key, codes);
    });
  }

  /** How wide a page's letters stand in the font, at a size of one. */
  widths(font: DrawFont): [ch: string, wide: number][] {
    return [...(this.seen.get(keyOf(font.entry)) ?? [])].map(([ch, code]) => [ch, font.width(code) / 1000]);
  }

  private everDrawn(font: DrawFont): ReadonlySet<number> {
    if (this.drawn === null) {
      this.drawn = new Map();
      for (const node of pageTree(this.doc))
        for (const g of drawnPage(this.doc, node).glyphs) {
          const f = g.show.state.font;
          const code = g.show.glyphs[g.k]?.code;
          if (f === null || code === undefined) continue;
          const key = keyOf(f.entry);
          this.drawn.set(key, (this.drawn.get(key) ?? new Set()).add(code));
        }
    }
    return this.drawn.get(keyOf(font.entry)) ?? new Set();
  }

  /** The code of `ch` in the font, or null where the font as the file holds it cannot be told to draw it. */
  code(font: DrawFont, ch: string): number | null {
    if (!writable(this.doc, font)) return null;
    const seen = this.seen.get(keyOf(font.entry))?.get(ch);
    if (seen !== undefined) return seen;
    const code = font.encode(ch).codes[0];
    if (code === undefined) return null;
    return whole(this.doc, font, code) || this.everDrawn(font).has(code) ? code : null;
  }

  /** The codes of `text`'s letters, a blank none can draw as null; the letters the font lacks when it lacks any. */
  codes(font: DrawFont, text: string): { codes: (number | null)[]; missing: string[] } {
    const codes = [...text].map((ch) => this.code(font, ch));
    const missing = [...text].filter((ch, i) => codes[i] === null && ch.trim() !== "");
    return { codes, missing: [...new Set(missing)] };
  }
}
