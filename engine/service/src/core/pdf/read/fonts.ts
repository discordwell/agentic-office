// Fonts as the model sees them: can a value be drawn in a font, and can printed text be changed in it. fsType comes
// from the embedded program's OS/2 table: a restricted font is never drawn from the file, and a subset draws only the
// characters it holds. Every font a page's resources name, form XObjects' included.
import type { FontFact } from "@agentic-office/contracts";
import type { ObjRef } from "@agentic-office/types";
import { dictOf, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { arrayAt, at, nameAt, resolve } from "./values.ts";

const STANDARD_14 = new Set([
  "Times-Roman",
  "Times-Bold",
  "Times-Italic",
  "Times-BoldItalic",
  "Helvetica",
  "Helvetica-Bold",
  "Helvetica-Oblique",
  "Helvetica-BoldOblique",
  "Courier",
  "Courier-Bold",
  "Courier-Oblique",
  "Courier-BoldOblique",
  "Symbol",
  "ZapfDingbats",
]);
const STANDARD_ENCODINGS = new Set([
  "WinAnsiEncoding",
  "MacRomanEncoding",
  "StandardEncoding",
  "MacExpertEncoding",
]);
const SUBSET = /^[A-Z]{6}\+/u;

/** OS/2 fsType from an sfnt (TrueType or OpenType) program: null when it is no sfnt or has no OS/2 table. */
export function fsTypeOf(program: Uint8Array): number | null {
  const u16 = (at: number): number => ((program[at] ?? 0) << 8) | (program[at + 1] ?? 0);
  const u32 = (at: number): number => ((u16(at) << 16) | u16(at + 2)) >>> 0;
  const version = u32(0);
  const sfnt = version === 0x00010000 || version === 0x4f54544f || version === 0x74727565;
  if (!sfnt || program.length < 12) return null;
  const tables = u16(4);
  for (let i = 0; i < tables; i++) {
    const record = 12 + i * 16;
    if (record + 16 > program.length) return null;
    const tag = String.fromCharCode(...program.subarray(record, record + 4));
    if (tag !== "OS/2") continue;
    const offset = u32(record + 8);
    return offset + 10 <= program.length ? u16(offset + 8) : null;
  }
  return null;
}

/** The descriptor's embedded program: FontFile2, or FontFile3 of subtype OpenType, as sfnt; others read no fsType. */
function program(
  doc: ObjectDoc,
  descriptor: PdfValue | null,
): { embedded: boolean; sfnt: Uint8Array | null } {
  const file = (key: string): PdfValue | null => at(doc, descriptor, key);
  const ff2 = dictOf(descriptor)?.get("FontFile2");
  const ff3 = dictOf(descriptor)?.get("FontFile3");
  const embedded =
    file("FontFile") !== null || file("FontFile2") !== null || file("FontFile3") !== null;
  const stream = ff2 ?? (nameAt(doc, ff3 ?? null, "Subtype") === "OpenType" ? ff3 : undefined);
  if (stream?.t !== "ref") return { embedded, sfnt: null };
  const decoded = doc.decoded(stream.v);
  return { embedded, sfnt: decoded instanceof Uint8Array ? decoded : null };
}

function unicodeOf(
  doc: ObjectDoc,
  font: PdfValue,
  subtype: string,
  base: string,
): FontFact["unicode"] {
  if (at(doc, font, "ToUnicode") !== null) return "to_unicode";
  if (subtype === "Type0") {
    const encoding = nameAt(doc, font, "Encoding") ?? "";
    return encoding.startsWith("Identity") || encoding === "" ? "none" : "standard_encoding";
  }
  if (subtype === "Type3") return "none";
  const encoding = at(doc, font, "Encoding");
  const named = encoding?.t === "name" ? encoding.v : nameAt(doc, encoding, "BaseEncoding");
  if (named !== null && STANDARD_ENCODINGS.has(named)) return "standard_encoding";
  if (encoding?.t === "dict" || STANDARD_14.has(base.replace(SUBSET, "")))
    return "standard_encoding";
  return "none";
}

const TYPES = new Set(["TrueType", "Type0", "Type3", "MMType1"]);

function typeOf(subtype: string, embedded: boolean, baseFont: string): FontFact["type"] {
  if (subtype === "Type1" && !embedded && STANDARD_14.has(baseFont)) return "standard14";
  return TYPES.has(subtype) ? (subtype as FontFact["type"]) : "Type1";
}

export function fontFact(doc: ObjectDoc, ref: ObjRef): FontFact | null {
  const font = resolve(doc, { t: "ref", v: ref });
  if (dictOf(font) === null || font === null) return null;
  const subtype = nameAt(doc, font, "Subtype") ?? "";
  const baseFont = nameAt(doc, font, "BaseFont") ?? "";
  const descendant =
    subtype === "Type0" ? resolve(doc, arrayAt(doc, font, "DescendantFonts")[0]) : font;
  const { embedded, sfnt } = program(doc, at(doc, descendant, "FontDescriptor"));
  const type = typeOf(subtype, embedded, baseFont);
  return {
    ref,
    baseFont,
    subset: SUBSET.test(baseFont),
    embedded: embedded || subtype === "Type3",
    type,
    fsType: sfnt === null ? null : fsTypeOf(sfnt),
    unicode: unicodeOf(doc, font, subtype, baseFont),
  };
}

/** The font dictionaries a resources dictionary names, form XObjects' and Type 3 glyphs' resources included. */
export function fontRefs(doc: ObjectDoc, resources: PdfValue | null): Map<ObjRef, string> {
  const out = new Map<ObjRef, string>();
  const seen = new Set<unknown>();
  const walk = (res: PdfValue | null, depth: number): void => {
    const dict = dictOf(res);
    if (dict === null || seen.has(dict) || depth > 8) return;
    seen.add(dict);
    for (const v of dictOf(at(doc, res, "Font"))?.values() ?? []) {
      if (v.t !== "ref" || out.has(v.v)) continue;
      out.set(v.v, nameAt(doc, v, "BaseFont") ?? "");
      walk(at(doc, v, "Resources"), depth + 1);
    }
    for (const x of dictOf(at(doc, res, "XObject"))?.values() ?? [])
      if (nameAt(doc, x, "Subtype") === "Form") walk(at(doc, x, "Resources"), depth + 1);
  };
  walk(resolve(doc, resources), 0);
  return out;
}

/** The font PDFium names for a character: the resources' font whose /BaseFont, subset tag dropped, is that name. */
export function fontNamed(fonts: ReadonlyMap<ObjRef, string>, name: string): ObjRef | null {
  if (name === "") return null;
  for (const [ref, base] of fonts)
    if (base === name || base.replace(SUBSET, "") === name) return ref;
  return null;
}
