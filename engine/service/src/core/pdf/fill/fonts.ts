// The font a field's value is drawn in: the /DA font from the form's /DR, never a font added. A simple font draws
// a character its encoding gives a code; a subset draws only the codes its /Widths gives a width; an embedded
// program whose fsType says restricted is never drawn from; a Type 0 font draws a character its ToUnicode map
// gives a code. Widths come from /Widths or /W, else the standard 14 metrics.
import type { ObjRef } from "@agentic-office/types";
import {
  arrayOf,
  dictOf,
  nameOf,
  numOf,
  refOf,
  type ObjectDoc,
  type PdfValue,
} from "../objects/index.ts";
import { fontRefs } from "../read/fonts.ts";
import { at, catalogOf, fsTypeOf, resolve } from "../read/index.ts";
import type { PageNode } from "../read/pages.ts";
import { baseNames, baseOf, glyphChar, type BaseEncoding } from "./encodings.ts";
import { familyOf, standardWidth, STANDARD_EXTENT } from "./metrics.ts";
import { toUnicodeMap } from "./tounicode.ts";

export interface DrawFont {
  /** The resource name the /DA and the appearance's /Resources use. */
  readonly name: string;
  /** The /DR entry as stored: a reference, or the font dictionary itself. */
  readonly entry: PdfValue;
  readonly baseFont: string;
  readonly twoByte: boolean;
  /** Thousandths of the size. */
  readonly ascent: number;
  readonly descent: number;
  /** The codes of each character, or the characters the font cannot draw. */
  encode(text: string): { readonly codes: readonly number[]; readonly missing: readonly string[] };
  /** The width of a code in thousandths. */
  width(code: number): number;
  /** The characters codes stand for: what decode.ts reads back. */
  char(code: number): string | null;
}

const FIXED = 1 << 0;
const SYMBOLIC = 1 << 2;

/** The form's /DR /Font entry named `name`, as stored. */
export function resourceFont(doc: ObjectDoc, name: string): PdfValue | null {
  const fonts = dictOf(at(doc, at(doc, at(doc, catalogOf(doc), "AcroForm"), "DR"), "Font"));
  return fonts?.get(name) ?? null;
}

function program(
  doc: ObjectDoc,
  descriptor: PdfValue | null,
): { embedded: boolean; restricted: boolean } {
  const files = ["FontFile", "FontFile2", "FontFile3"].map((k) =>
    dictOf(resolve(doc, descriptor))?.get(k),
  );
  const embedded = files.some((f) => f !== undefined);
  const ref = refOf(files[1] ?? files[2]);
  const data = ref === null ? null : doc.decoded(ref);
  const fsType = data instanceof Uint8Array ? fsTypeOf(data) : null;
  // fsType 2 alone is restricted licence embedding: the program may not be used to draw new text.
  return { embedded, restricted: fsType !== null && (fsType & 0x000e) === 0x0002 };
}

function extent(
  doc: ObjectDoc,
  descriptor: PdfValue | null,
  base: string,
): { ascent: number; descent: number } {
  const family = familyOf(base);
  const std = family === null ? { ascent: 800, descent: -200 } : STANDARD_EXTENT[family];
  const read = numOf(at(doc, descriptor, "Ascent"));
  const below = numOf(at(doc, descriptor, "Descent"));
  const ascent = read !== null && read > 0 ? read : std.ascent;
  const descent = below !== null && below < 0 ? below : std.descent;
  // Many forms' fonts give the bounding box as /Ascent and /Descent (USCIS's Courier New: 1221 and -710), which put a
  // multi-line field's first line 12 pt down a 24 pt box: scaled to one em, as a line takes.
  const span = ascent - descent;
  return span <= 1100
    ? { ascent, descent }
    : { ascent: Math.round((ascent * 1000) / span), descent: Math.round((descent * 1000) / span) };
}

/** The codes 0 to 255 as characters: the base encoding, then /Differences, then a ToUnicode map over both. */
function simpleChars(
  doc: ObjectDoc,
  font: PdfValue,
  symbolic: boolean,
  base: string,
): (string | null)[] {
  const encoding = at(doc, font, "Encoding");
  const subtype = nameOf(at(doc, font, "Subtype"));
  const fallback: BaseEncoding =
    symbolic || familyOf(base) === null
      ? "ascii"
      : subtype === "TrueType"
        ? "WinAnsiEncoding"
        : "StandardEncoding";
  const named = encoding?.t === "name" ? encoding.v : nameOf(at(doc, encoding, "BaseEncoding"));
  const names = baseNames(baseOf(named, fallback));
  let code = 0;
  for (const item of arrayOf(at(doc, encoding, "Differences")) ?? []) {
    const v = resolve(doc, item);
    if (v?.t === "num") code = v.v;
    else if (v?.t === "name" && code >= 0 && code < 256) names[code++] = v.v;
  }
  const chars = names.map((n) => (n === "" ? null : glyphChar(n)));
  const map = toUnicodeMap(doc, dictOf(font)?.get("ToUnicode") ?? null, 1);
  for (const [c, text] of map) if (c < 256) chars[c] = text;
  return chars;
}

function simpleWidths(
  doc: ObjectDoc,
  font: PdfValue,
  descriptor: PdfValue | null,
): Map<number, number> {
  const out = new Map<number, number>();
  const first = numOf(at(doc, font, "FirstChar")) ?? 0;
  // A Type 3 font's widths are in its glyphs' own space, which its /FontMatrix sets (ISO 32000-2 9.6.4).
  const matrix = arrayOf(at(doc, font, "FontMatrix"));
  const unit = matrix === null ? 1 : (numOf(resolve(doc, matrix[0])) ?? 0.001) * 1000;
  (arrayOf(at(doc, font, "Widths")) ?? []).forEach((w, i) => {
    const n = numOf(resolve(doc, w));
    if (n !== null) out.set(first + i, n * unit);
  });
  const missing = numOf(at(doc, descriptor, "MissingWidth"));
  if (missing !== null) out.set(-1, missing);
  return out;
}

function simpleFont(doc: ObjectDoc, name: string, entry: PdfValue, font: PdfValue): DrawFont {
  const base = nameOf(at(doc, font, "BaseFont")) ?? name;
  const descriptor = at(doc, font, "FontDescriptor");
  const flags = numOf(at(doc, descriptor, "Flags")) ?? 0;
  const symbolic = (flags & SYMBOLIC) !== 0 || /Symbol|Dingbats|ZaDb/u.test(base);
  const chars = simpleChars(doc, font, symbolic, base);
  const widths = simpleWidths(doc, font, descriptor);
  const { embedded, restricted } = program(doc, descriptor);
  const subset = /^[A-Z]{6}\+/u.test(base);
  const family = familyOf(base) ?? ((flags & FIXED) !== 0 ? "courier" : null);
  const codeOf = new Map<string, number>();
  chars.forEach((c, i) => {
    const held = !subset || (widths.get(i) ?? 0) > 0;
    if (c !== null && held && !codeOf.has(c)) codeOf.set(c, i);
  });
  const width = (code: number): number => {
    const own = widths.get(code);
    if (own !== undefined) return own;
    const ch = chars[code] ?? null;
    if (!embedded && family !== null && ch !== null) return standardWidth(family, ch);
    return widths.get(-1) ?? 500;
  };
  return {
    name,
    entry,
    baseFont: base,
    twoByte: false,
    ...extent(doc, descriptor, base),
    encode(text) {
      const codes: number[] = [];
      const missing: string[] = [];
      for (const ch of text) {
        const code = restricted ? undefined : codeOf.get(ch);
        if (code === undefined) missing.push(ch);
        else codes.push(code);
      }
      return { codes, missing };
    },
    width,
    char: (code) => chars[code] ?? null,
  };
}

/** /W: [first [w...]] and [first last w] runs. */
function cidWidths(doc: ObjectDoc, w: PdfValue | null): Map<number, number> {
  const out = new Map<number, number>();
  const items = (arrayOf(w) ?? []).map((x) => resolve(doc, x));
  for (let i = 0; i < items.length;) {
    const first = numOf(items[i]);
    const next = items[i + 1];
    if (first === null || next === undefined) break;
    if (next?.t === "array") {
      next.v.forEach((x, k) => {
        const n = numOf(resolve(doc, x));
        if (n !== null) out.set(first + k, n);
      });
      i += 2;
    } else {
      const last = numOf(next);
      const n = numOf(items[i + 2]);
      if (last !== null && n !== null)
        for (let k = 0; k < 65536 && first + k <= last; k++) out.set(first + k, n);
      i += 3;
    }
  }
  return out;
}

function compositeFont(doc: ObjectDoc, name: string, entry: PdfValue, font: PdfValue): DrawFont {
  const base = nameOf(at(doc, font, "BaseFont")) ?? name;
  const cid = resolve(doc, (arrayOf(at(doc, font, "DescendantFonts")) ?? [])[0]);
  const descriptor = at(doc, cid, "FontDescriptor");
  const widths = cidWidths(doc, at(doc, cid, "W"));
  const dw = numOf(at(doc, cid, "DW")) ?? 1000;
  const encoding = nameOf(at(doc, font, "Encoding")) ?? "";
  const identity = /^Identity-[HV]$/u.test(encoding);
  // /W goes by the numbers of the glyphs. Of the encodings that have a name these write Unicode, and the character sets
  // of Adobe that they lead to all begin with the letters of ASCII, the blank as the first.
  const unicode = /^Uni(?:JIS|GB|CNS|KS)-(?:UCS2|UTF16)-H$/u.test(encoding);
  const glyphOf = (code: number): number => (!unicode ? code : code >= 0x20 && code <= 0x7e ? code - 0x1f : -1);
  const map = identity
    ? toUnicodeMap(doc, dictOf(font)?.get("ToUnicode") ?? null, 2)
    : new Map<number, string>();
  const { restricted } = program(doc, descriptor);
  const codeOf = new Map<string, number>();
  for (const [code, text] of map) if (!codeOf.has(text)) codeOf.set(text, code);
  return {
    name,
    entry,
    baseFont: base,
    twoByte: true,
    ...extent(doc, descriptor, base),
    encode(text) {
      const codes: number[] = [];
      const missing: string[] = [];
      for (const ch of text) {
        const code = restricted ? undefined : codeOf.get(ch);
        if (code === undefined) missing.push(ch);
        else codes.push(code);
      }
      return { codes, missing };
    },
    width: (code) => widths.get(glyphOf(code)) ?? dw,
    char: (code) => map.get(code) ?? null,
  };
}

/** Each file's fonts by reference and name: the pages of a long file name the same few, and to read one is to unpack its program. */
const read = new WeakMap<ObjectDoc, Map<string, DrawFont | null>>();

/** A font dictionary, as stored under `name` in a resources dictionary. */
export function fontFrom(doc: ObjectDoc, name: string, entry: PdfValue | null): DrawFont | null {
  if (entry?.t !== "ref") return fontOf(doc, name, entry);
  const own = read.get(doc) ?? new Map<string, DrawFont | null>();
  read.set(doc, own);
  const key = `${entry.v} ${name}`;
  const had = own.get(key);
  if (had !== undefined) return had;
  const font = fontOf(doc, name, entry);
  own.set(key, font);
  return font;
}

function fontOf(doc: ObjectDoc, name: string, entry: PdfValue | null): DrawFont | null {
  const font = resolve(doc, entry);
  if (entry === null || dictOf(font) === null || font === null) return null;
  return nameOf(at(doc, font, "Subtype")) === "Type0"
    ? compositeFont(doc, name, entry, font)
    : simpleFont(doc, name, entry, font);
}

/** The fonts the pages may draw with whose widths the file states, each once: what a converter drew its words with. */
export function measuredFonts(doc: ObjectDoc, pages: readonly PageNode[]): DrawFont[] {
  const refs = new Map(pages.flatMap(({ resources }) => [...fontRefs(doc, resources)]));
  return [...refs].flatMap(([ref, name]) => {
    const entry: PdfValue = { t: "ref", v: ref };
    const inner = resolve(doc, (arrayOf(at(doc, entry, "DescendantFonts")) ?? [])[0]);
    const widths = inner === null ? at(doc, entry, "Widths") : at(doc, inner, "W");
    return arrayOf(widths) === null ? [] : (fontFrom(doc, name, entry) ?? []);
  });
}

/** The fonts a stream's own /Resources name, by name. */
export const ownFonts =
  (doc: ObjectDoc, stream: ObjRef) =>
  (name: string): DrawFont | null =>
    fontFrom(
      doc,
      name,
      dictOf(at(doc, at(doc, { t: "ref", v: stream }, "Resources"), "Font"))?.get(name) ?? null,
    );

/** The font a /DA names, read from the form's /DR; null when /DR holds no font of that name. */
export const drawFont = (doc: ObjectDoc, name: string): DrawFont | null =>
  fontFrom(doc, name, resourceFont(doc, name));

/** A text's width at `size` points. */
export function textWidth(font: DrawFont, codes: readonly number[], size: number): number {
  return (codes.reduce((sum, c) => sum + font.width(c), 0) * size) / 1000;
}
