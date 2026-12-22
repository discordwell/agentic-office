// Reading PdfValues through the object layer's references: every reader in read/ and sig/ follows a reference
// here, so a dangling one reads as null everywhere, as PDFium and qpdf read it.
import {
  arrayOf,
  bytesOf,
  dictOf,
  nameOf,
  numOf,
  type ObjectDoc,
  type PdfDict,
  type PdfValue,
} from "../objects/index.ts";

/** A value with its references followed: null for a missing or dangling one. */
export function resolve(doc: ObjectDoc, value: PdfValue | null | undefined): PdfValue | null {
  let v = value ?? null;
  for (let hops = 0; v?.t === "ref" && hops < 32; hops++) v = doc.get(v.v);
  return v?.t === "ref" ? null : v;
}

/** One key of a dictionary or stream, references followed on both sides. */
export const at = (
  doc: ObjectDoc,
  value: PdfValue | null | undefined,
  key: string,
): PdfValue | null => resolve(doc, dictOf(resolve(doc, value))?.get(key));

export const dictAt = (
  doc: ObjectDoc,
  value: PdfValue | null | undefined,
  key: string,
): PdfDict | null => dictOf(at(doc, value, key));
export const numAt = (
  doc: ObjectDoc,
  value: PdfValue | null | undefined,
  key: string,
): number | null => numOf(at(doc, value, key));
export const nameAt = (
  doc: ObjectDoc,
  value: PdfValue | null | undefined,
  key: string,
): string | null => nameOf(at(doc, value, key));
export const arrayAt = (
  doc: ObjectDoc,
  value: PdfValue | null | undefined,
  key: string,
): readonly PdfValue[] => arrayOf(at(doc, value, key)) ?? [];
export const textAt = (
  doc: ObjectDoc,
  value: PdfValue | null | undefined,
  key: string,
): string | null => {
  const b = bytesOf(at(doc, value, key));
  return b === null ? null : textString(b);
};

/** The catalog: the newest trailer's /Root. */
export const catalogOf = (doc: ObjectDoc): PdfValue | null => at(doc, doc.trailer, "Root");

/** An array of numbers, or null when any item is not a number. */
export function numbers(doc: ObjectDoc, value: PdfValue | null | undefined): number[] | null {
  const items = arrayOf(resolve(doc, value));
  if (items === null) return null;
  const out = items.map((v) => numOf(resolve(doc, v)));
  return out.every((n) => n !== null) ? out : null;
}

// PDFDocEncoding's codes that differ from Latin-1 (ISO 32000-2 Annex D.3).
const PDF_DOC: Readonly<Record<number, number>> = {
  0x18: 0x02d8,
  0x19: 0x02c7,
  0x1a: 0x02c6,
  0x1b: 0x02d9,
  0x1c: 0x02dd,
  0x1d: 0x02db,
  0x1e: 0x02da,
  0x1f: 0x02dc,
  0x80: 0x2022,
  0x81: 0x2020,
  0x82: 0x2021,
  0x83: 0x2026,
  0x84: 0x2014,
  0x85: 0x2013,
  0x86: 0x0192,
  0x87: 0x2044,
  0x88: 0x2039,
  0x89: 0x203a,
  0x8a: 0x2212,
  0x8b: 0x2030,
  0x8c: 0x201e,
  0x8d: 0x201c,
  0x8e: 0x201d,
  0x8f: 0x2018,
  0x90: 0x2019,
  0x91: 0x201a,
  0x92: 0x2122,
  0x93: 0xfb01,
  0x94: 0xfb02,
  0x95: 0x0141,
  0x96: 0x0152,
  0x97: 0x0160,
  0x98: 0x0178,
  0x99: 0x017d,
  0x9a: 0x0131,
  0x9b: 0x0142,
  0x9c: 0x0153,
  0x9d: 0x0161,
  0x9e: 0x017e,
  0xa0: 0x20ac,
};

/** A text string (ISO 32000-2 7.9.2.2): UTF-16BE or UTF-8 after their byte order marks, else PDFDocEncoding. */
export function textString(b: Uint8Array): string {
  if (b[0] === 0xfe && b[1] === 0xff) {
    let out = "";
    for (let i = 2; i + 1 < b.length; i += 2)
      out += String.fromCharCode(((b[i] ?? 0) << 8) | (b[i + 1] ?? 0));
    return out;
  }
  if (b[0] === 0xef && b[1] === 0xbb && b[2] === 0xbf)
    return new TextDecoder().decode(b.subarray(3));
  let out = "";
  for (const c of b) out += String.fromCharCode(PDF_DOC[c] ?? c);
  return out;
}

/**
 * A name's bytes read as a text string, as PDFium gives a box's state as its value: "☒", the bytes E2 98 92, reads
 * "âŸ™" there, where PDF.js and this reader keep the bytes.
 */
export const nameText = (name: string): string =>
  textString(Uint8Array.from(name, (c) => c.charCodeAt(0) & 0xff));

const DATE =
  /^(?:D:)?(\d{4})(?:[-/.]?(\d{2}))?(?:[-/.]?(\d{2}))?(?:[T ]?(\d{2}))?(?::?(\d{2}))?(?::?(\d{2})(?:\.\d+)?)?([Zz+-])?(\d{2})?[':]?(\d{2})?'?/u;
const upTo = (n: string | undefined, most: number): n is string => n !== undefined && Number(n) >= 1 && Number(n) <= most;

/**
 * A PDF date, "D:YYYYMMDDHHmmSSOHH'mm'", as ISO 8601, no finer than it is given: a program may leave out the time, the
 * day or the month, or write zeros for them. Other words as stored, without the blanks and commas a program put round a
 * part it did not have; null where nothing names a day.
 */
export function pdfDate(text: string): string | null {
  const words = text.trim();
  const [, y = "", mo, d, h, mi = "00", s = "00", sign, oh = "00", om = "00"] = DATE.exec(words) ?? [];
  if (y === "") return /[1-9]/u.test(words) ? words.replace(/^[\s,]+|[\s,]+$/gu, "") : null;
  if (y === "0000") return null;
  if (!upTo(mo, 12)) return y;
  if (!upTo(d, 31)) return `${y}-${mo}`;
  if (h === undefined) return `${y}-${mo}-${d}`;
  const zone = sign === undefined ? "" : sign === "Z" || sign === "z" ? "Z" : `${sign}${oh}:${om}`;
  return `${y}-${mo}-${d}T${h}:${mi}:${s}${zone}`;
}

/** A name tree's leaves, in key order, each key as text. A tree that loops is read once per node. */
export function nameTree(
  doc: ObjectDoc,
  root: PdfValue | null,
): { key: string; value: PdfValue | null }[] {
  const out: { key: string; value: PdfValue | null }[] = [];
  const seen = new Set<PdfDict>();
  const walk = (node: PdfDict | null, depth: number): void => {
    if (node === null || seen.has(node) || depth > 32) return;
    seen.add(node);
    const names = arrayOf(resolve(doc, node.get("Names"))) ?? [];
    for (let i = 0; i + 1 < names.length; i += 2) {
      const key = resolve(doc, names[i]);
      const text = key?.t === "str" ? textString(key.v) : key?.t === "name" ? key.v : "";
      out.push({ key: text, value: names[i + 1] ?? null });
    }
    for (const kid of arrayOf(resolve(doc, node.get("Kids"))) ?? [])
      walk(dictOf(resolve(doc, kid)), depth + 1);
  };
  walk(dictOf(resolve(doc, root)), 0);
  return out;
}
