// The core's own reader of PDF syntax (ISO 32000-2 section 7.2 and 7.3): xref tables, trailers, cross-reference
// streams, the encryption dictionary, and each object at the offset its chain entry gives. It runs before any library
// sees the bytes, so an encrypted file is found without pdf-lib.
import { objRef, type PdfValue } from "./value.ts";

const WHITE = new Set([0x00, 0x09, 0x0a, 0x0c, 0x0d, 0x20]);
const DELIM = new Set([0x28, 0x29, 0x3c, 0x3e, 0x5b, 0x5d, 0x7b, 0x7d, 0x2f, 0x25]);
const isDigit = (b: number | undefined): boolean => b !== undefined && b >= 0x30 && b <= 0x39;
const isRegular = (b: number | undefined): b is number =>
  b !== undefined && !WHITE.has(b) && !DELIM.has(b);
const hexValue = (b: number): number => {
  if (b >= 0x30 && b <= 0x39) return b - 0x30;
  if (b >= 0x41 && b <= 0x46) return b - 0x37;
  if (b >= 0x61 && b <= 0x66) return b - 0x57;
  return -1;
};

export class PdfSyntaxError extends Error {}

/** A cursor over the file's bytes. */
export class Cursor {
  readonly bytes: Uint8Array;
  at: number;

  constructor(bytes: Uint8Array, at: number) {
    this.bytes = bytes;
    this.at = at;
  }

  peek(): number | undefined {
    return this.bytes[this.at];
  }

  /** Skips white space and comments. */
  skip(): void {
    for (;;) {
      const b = this.bytes[this.at];
      if (b === undefined) return;
      if (WHITE.has(b)) this.at++;
      else if (b === 0x25)
        while (this.at < this.bytes.length && !isEol(this.bytes[this.at])) this.at++;
      else return;
    }
  }

  /** True, and past it, when the next token is this keyword. */
  keyword(word: string): boolean {
    this.skip();
    for (let i = 0; i < word.length; i++)
      if (this.bytes[this.at + i] !== word.charCodeAt(i)) return false;
    if (isRegular(this.bytes[this.at + word.length])) return false;
    this.at += word.length;
    return true;
  }

  /** An unsigned integer, or null with the cursor unmoved. */
  integer(): number | null {
    this.skip();
    let at = this.at;
    let n = 0;
    while (isDigit(this.bytes[at])) n = n * 10 + ((this.bytes[at++] ?? 0) - 0x30);
    if (at === this.at || isRegular(this.bytes[at])) return null;
    this.at = at;
    return n;
  }
}

const isEol = (b: number | undefined): boolean => b === 0x0a || b === 0x0d;

/** One direct object, with `n g R` read as a reference. Throws PdfSyntaxError on anything else. */
export function readValue(c: Cursor, depth = 0): PdfValue {
  if (depth > 64) throw new PdfSyntaxError("objects nested past 64 levels");
  c.skip();
  const b = c.peek();
  if (b === undefined) throw new PdfSyntaxError("the file ends inside an object");
  if (b === 0x2f) return { t: "name", v: readName(c) };
  if (b === 0x28) return { t: "str", v: readLiteral(c) };
  if (b === 0x3c && c.bytes[c.at + 1] === 0x3c) return readDict(c, depth);
  if (b === 0x3c) return { t: "str", v: readHex(c) };
  if (b === 0x5b) return readArray(c, depth);
  if (isDigit(b) || b === 0x2b || b === 0x2d || b === 0x2e) return readNumberOrRef(c);
  for (const [word, value] of KEYWORDS) if (c.keyword(word)) return value;
  throw new PdfSyntaxError(`unexpected byte ${b} at ${c.at}`);
}

const KEYWORDS: readonly (readonly [string, PdfValue])[] = [
  ["true", { t: "bool", v: true }],
  ["false", { t: "bool", v: false }],
  ["null", { t: "null", v: null }],
];

function readName(c: Cursor): string {
  c.at++;
  let out = "";
  for (;;) {
    const b = c.bytes[c.at];
    if (!isRegular(b)) return out;
    const hi = hexValue(c.bytes[c.at + 1] ?? 0);
    const lo = hexValue(c.bytes[c.at + 2] ?? 0);
    if (b === 0x23 && hi >= 0 && lo >= 0) {
      out += String.fromCharCode(hi * 16 + lo);
      c.at += 3;
    } else {
      out += String.fromCharCode(b);
      c.at++;
    }
  }
}

const ESCAPES: Readonly<Record<number, number>> = {
  0x6e: 0x0a,
  0x72: 0x0d,
  0x74: 0x09,
  0x62: 0x08,
  0x66: 0x0c,
};

function readLiteral(c: Cursor): Uint8Array {
  c.at++;
  const out: number[] = [];
  let open = 1;
  for (;;) {
    const b = c.bytes[c.at++];
    if (b === undefined) throw new PdfSyntaxError("a string runs to the end of the file");
    if (b === 0x29 && --open === 0) return Uint8Array.from(out);
    if (b === 0x28) open++;
    if (b !== 0x5c) {
      out.push(b);
      continue;
    }
    const e = c.bytes[c.at++] ?? 0;
    if (ESCAPES[e] !== undefined) out.push(ESCAPES[e]);
    else if (e >= 0x30 && e <= 0x37) out.push(readOctal(c, e));
    else if (e === 0x0d) {
      if (c.bytes[c.at] === 0x0a) c.at++;
    } else if (e !== 0x0a) out.push(e);
  }
}

function readOctal(c: Cursor, first: number): number {
  let n = first - 0x30;
  for (let i = 0; i < 2; i++) {
    const d = c.bytes[c.at] ?? 0;
    if (d < 0x30 || d > 0x37) break;
    n = n * 8 + (d - 0x30);
    c.at++;
  }
  return n & 0xff;
}

function readHex(c: Cursor): Uint8Array {
  c.at++;
  const nibbles: number[] = [];
  for (;;) {
    const b = c.bytes[c.at++];
    if (b === undefined) throw new PdfSyntaxError("a hex string runs to the end of the file");
    if (b === 0x3e) break;
    const h = hexValue(b);
    if (h >= 0) nibbles.push(h);
    else if (!WHITE.has(b)) throw new PdfSyntaxError(`a hex string holds byte ${b}`);
  }
  if (nibbles.length % 2 === 1) nibbles.push(0);
  return Uint8Array.from(
    { length: nibbles.length / 2 },
    (_, i) => (nibbles[2 * i] ?? 0) * 16 + (nibbles[2 * i + 1] ?? 0),
  );
}

function readDict(c: Cursor, depth: number): PdfValue {
  c.at += 2;
  const out = new Map<string, PdfValue>();
  for (;;) {
    c.skip();
    if (c.peek() === 0x3e && c.bytes[c.at + 1] === 0x3e) {
      c.at += 2;
      return { t: "dict", v: out };
    }
    // A stray word where a key should stand, as after a name with a blank in it, is passed over, as viewers do.
    const from = c.at;
    while (out.size > 0 && isRegular(c.peek())) c.at++;
    if (c.at > from) {
      const word = String.fromCharCode(...c.bytes.subarray(from, Math.min(c.at, from + 12)));
      if (["stream", "endstream", "endobj", "obj"].includes(word)) throw new PdfSyntaxError(`a dictionary at ${from} is not closed before ${word}`);
      continue;
    }
    if (c.peek() !== 0x2f) throw new PdfSyntaxError(`a dictionary key at ${c.at} is not a name`);
    const key = readName(c);
    out.set(key, readValue(c, depth + 1));
  }
}

function readArray(c: Cursor, depth: number): PdfValue {
  c.at++;
  const out: PdfValue[] = [];
  for (;;) {
    c.skip();
    if (c.peek() === 0x5d) {
      c.at++;
      return { t: "array", v: out };
    }
    out.push(readValue(c, depth + 1));
  }
}

function readNumberOrRef(c: Cursor): PdfValue {
  const start = c.at;
  const num = c.integer();
  if (num !== null) {
    const back = c.at;
    const gen = c.integer();
    if (gen !== null && c.keyword("R")) return { t: "ref", v: objRef(num, gen) };
    c.at = back;
    return { t: "num", v: num };
  }
  c.at = start;
  let text = "";
  while (isRegular(c.peek())) text += String.fromCharCode(c.bytes[c.at++] ?? 0);
  const v = Number(text);
  if (text === "" || !Number.isFinite(v))
    throw new PdfSyntaxError(`"${text}" at ${start} is not a number`);
  return { t: "num", v };
}

/**
 * An indirect object `n g obj` at `at`: its number, generation and value. A stream's data is the /Length bytes after
 * the stream keyword's end of line, `length` resolving an indirect /Length. Where those bytes are not followed by
 * "endstream", the data runs to the next "endstream", as PDFium and qpdf read it.
 */
export function readIndirect(
  bytes: Uint8Array,
  at: number,
  length: (ref: PdfValue) => number | null = () => null,
): { readonly num: number; readonly gen: number; readonly value: PdfValue; readonly end: number } {
  const c = new Cursor(bytes, at);
  const num = c.integer();
  const gen = c.integer();
  if (num === null || gen === null || !c.keyword("obj"))
    throw new PdfSyntaxError(`no "n g obj" at byte ${at}`);
  const value = readValue(c);
  if (value.t !== "dict" || !c.keyword("stream")) return { num, gen, value, end: c.at };
  if (c.bytes[c.at] === 0x0d) c.at++;
  if (c.bytes[c.at] === 0x0a) c.at++;
  const declared = value.v.get("Length");
  const n = declared?.t === "num" ? declared.v : declared === undefined ? null : length(declared);
  const start = c.at;
  const end =
    n !== null && n >= 0 && start + n <= bytes.length && endsStream(bytes, start + n)
      ? start + n
      : scannedEnd(bytes, start);
  if (end === null) throw new PdfSyntaxError(`the stream at byte ${at} has no "endstream"`);
  const raw = bytes.subarray(start, end);
  return { num, gen, value: { t: "stream", v: { dict: value.v, raw } }, end };
}

function endsStream(bytes: Uint8Array, at: number): boolean {
  const c = new Cursor(bytes, at);
  c.skip();
  return c.keyword("endstream");
}

/** The data's end before the next "endstream" and the end of line ahead of it, or null. */
function scannedEnd(bytes: Uint8Array, start: number): number | null {
  let end = indexOf(bytes, ENDSTREAM, start);
  if (end < 0) return null;
  if (end > start && bytes[end - 1] === 0x0a) end--;
  if (end > start && bytes[end - 1] === 0x0d) end--;
  return end;
}

/** The offset just past the next "%%EOF" from `from` and the end of line after it, or null. */
export function eofEnd(bytes: Uint8Array, from: number): number | null {
  const at = indexOf(bytes, EOF, from);
  if (at < 0) return null;
  let end = at + EOF.length;
  if (bytes[end] === 0x0d) end++;
  if (bytes[end] === 0x0a) end++;
  return end;
}

export const latin1Bytes = (text: string): Uint8Array =>
  Uint8Array.from(text, (ch) => ch.charCodeAt(0) & 0xff);
const EOF = latin1Bytes("%%EOF");
const ENDSTREAM = latin1Bytes("endstream");

/** The first index of `needle` at or after `from`, or -1. */
export function indexOf(bytes: Uint8Array, needle: Uint8Array, from = 0): number {
  const first = needle[0];
  outer: for (
    let i = bytes.indexOf(first ?? 0, from);
    i >= 0;
    i = bytes.indexOf(first ?? 0, i + 1)
  ) {
    for (let k = 1; k < needle.length; k++) if (bytes[i + k] !== needle[k]) continue outer;
    return i;
  }
  return -1;
}

/** The last index of `needle` that ends at or before `before`, or -1. */
export function lastIndexOf(
  bytes: Uint8Array,
  needle: Uint8Array,
  before: number = bytes.length,
): number {
  outer: for (let i = before - needle.length; i >= 0; i--) {
    for (let k = 0; k < needle.length; k++) if (bytes[i + k] !== needle[k]) continue outer;
    return i;
  }
  return -1;
}
