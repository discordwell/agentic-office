// Whether every reader draws the letters a page shows in an embedded font of two bytes a letter. A page's codes name
// characters by number (CIDs); a CFF font made for that lists its own numbers in its charset, and ISO 32000-2 9.7.4.2
// has a reader look the number up there. Some readers take it for the glyph's place in the font instead. Where a cut
// down font has the two apart, the letters show in one reader and are blank, or others, in the next.
import { arrayOf, dictOf, nameOf, refOf, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import type { DrawFont } from "../fill/fonts.ts";
import { at, resolve } from "../read/values.ts";
import { cffGlyphs } from "./cff.ts";
import { Bytes, tablesOf } from "./sfnt.ts";
import { trueTypeGlyphs } from "./truetype.ts";

/** The glyphs of a font program: how many, which of them draw nothing, and the glyph each listed character has. */
export interface Glyphs {
  readonly count: number;
  readonly blank: (glyph: number) => boolean;
  /** Where a glyph's ink starts and ends beside its origin, in thousandths of the size; null where the font is not read for it. */
  readonly ink: (glyph: number) => readonly [number, number] | null;
  /** Null for a font that lists none: a character's number is its glyph's. */
  readonly listed: ((cid: number) => number | undefined) | null;
}

export type Fault =
  /** Drawn by readers that take the number for the glyph's place, blank or another letter in those that go by the list. */
  | "unlisted"
  /** The other way round. */
  | "unplaced"
  /** Drawn by no reader. */
  | "empty"
  /** Drawn as the box that the font has for a letter it lacks. */
  | "boxed";

export interface Agreed {
  /** What is wrong with a code of a font, as a page shows it; null where nothing is, or where it cannot be told. */
  readonly fault: (code: number) => Fault | null;
  /** Its glyph's ink, as `Glyphs` has it. */
  readonly ink: Glyphs["ink"];
}

const UNKNOWN: Agreed = { fault: () => null, ink: () => null };

/** The two ways of finding a character's glyph held against each other. */
const faultBy =
  (g: Glyphs, glyphOf: (cid: number) => number, placed: boolean): Agreed["fault"] =>
  (cid) => {
    const shown = (glyph: number | undefined): boolean => glyph !== undefined && glyph > 0 && glyph < g.count && !g.blank(glyph);
    const lacked = (glyph: number | undefined): boolean => glyph === undefined || glyph === 0 || glyph >= g.count;
    const place = glyphOf(cid);
    const listed = g.listed === null ? place : g.listed(cid);
    const none = lacked(listed) && lacked(place) && !g.blank(0) ? "boxed" : "empty";
    if (listed === place || !placed) return shown(listed) ? null : none;
    if (shown(listed) && shown(place)) return "unlisted";
    return shown(place) ? "unlisted" : shown(listed) ? "unplaced" : none;
  };

/** A CIDFontType2 font's map from characters to glyphs: a stream of two bytes each, or one number for the other. */
function mapOf(doc: ObjectDoc, value: PdfValue | null): ((cid: number) => number) | null {
  const ref = refOf(value);
  const data = ref === null ? null : doc.decoded(ref);
  if (!(data instanceof Uint8Array)) return nameOf(resolve(doc, value)) === "Identity" || value === null ? (cid) => cid : null;
  const b = new Bytes(data);
  return (cid) => b.u16(2 * cid);
}

/** How the readers find the letters of `font`: what is wrong with each of its codes. */
export function agreedOn(doc: ObjectDoc, font: DrawFont): Agreed {
  if (!font.twoByte || !/^Identity-[HV]$/u.test(nameOf(at(doc, font.entry, "Encoding")) ?? "")) return UNKNOWN;
  const inner = resolve(doc, (arrayOf(at(doc, font.entry, "DescendantFonts")) ?? [])[0]);
  const descriptor = dictOf(at(doc, inner, "FontDescriptor"));
  const file = refOf(descriptor?.get("FontFile2") ?? descriptor?.get("FontFile3") ?? null);
  const data = file === null ? null : doc.decoded(file);
  if (!(data instanceof Uint8Array)) return UNKNOWN;
  const b = new Bytes(data);
  const tables = b.u8(0) === 1 && b.u8(1) === 0 && b.u8(2) <= 4 ? null : tablesOf(b, 0);
  const cff = tables?.get("CFF ");
  const glyphs = tables === null ? cffGlyphs(data) : cff !== undefined ? cffGlyphs(b.part(cff.at, cff.at + cff.length)) : trueTypeGlyphs(b, tables);
  const map = nameOf(at(doc, inner, "Subtype")) === "CIDFontType2" ? mapOf(doc, dictOf(inner)?.get("CIDToGIDMap") ?? null) : (cid: number) => cid;
  return glyphs === null || map === null ? UNKNOWN : { fault: faultBy(glyphs, map, tables !== null), ink: (code) => glyphs.ink(map(code)) };
}
