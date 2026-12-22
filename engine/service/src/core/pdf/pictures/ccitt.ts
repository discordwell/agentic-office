// Fax coding read back to rows of one bit a pixel (ITU-T T.4 and T.6): a TIFF's Modified Huffman rows, Group 3 in one
// or two dimensions, and Group 4. A 1 in the rows is black.
import { Unread } from "./types.ts";

/** Codes in run order: 0 to 63, then the make-up codes 64 to 1728 by 64. */
const WHITE =
  "00110101 000111 0111 1000 1011 1100 1110 1111 10011 10100 00111 01000 001000 000011 110100 110101 101010 101011 0100111 0001100 0001000 0010111 0000011 0000100 0101000 0101011 0010011 0100100 0011000 00000010 00000011 00011010 00011011 00010010 00010011 00010100 00010101 00010110 00010111 00101000 00101001 00101010 00101011 00101100 00101101 00000100 00000101 00001010 00001011 01010010 01010011 01010100 01010101 00100100 00100101 01011000 01011001 01011010 01011011 01001010 01001011 00110010 00110011 00110100 11011 10010 010111 0110111 00110110 00110111 01100100 01100101 01101000 01100111 011001100 011001101 011010010 011010011 011010100 011010101 011010110 011010111 011011000 011011001 011011010 011011011 010011000 010011001 010011010 011000 010011011";
const BLACK =
  "0000110111 010 11 10 011 0011 0010 00011 000101 000100 0000100 0000101 0000111 00000100 00000111 000011000 0000010111 0000011000 0000001000 00001100111 00001101000 00001101100 00000110111 00000101000 00000010111 00000011000 000011001010 000011001011 000011001100 000011001101 000001101000 000001101001 000001101010 000001101011 000011010010 000011010011 000011010100 000011010101 000011010110 000011010111 000001101100 000001101101 000011011010 000011011011 000001010100 000001010101 000001010110 000001010111 000001100100 000001100101 000001010010 000001010011 000000100100 000000110111 000000111000 000000100111 000000101000 000001011000 000001011001 000000101011 000000101100 000001011010 000001100110 000001100111 0000001111 000011001000 000011001001 000001011011 000000110011 000000110100 000000110101 0000001101100 0000001101101 0000001001010 0000001001011 0000001001100 0000001001101 0000001110010 0000001110011 0000001110100 0000001110101 0000001110110 0000001110111 0000001010010 0000001010011 0000001010100 0000001010101 0000001011010 0000001011011 0000001100100 0000001100101";
/** The make-up codes of either colour, 1792 to 2560 by 64. */
const LONG =
  "00000001000 00000001100 00000001101 000000010010 000000010011 000000010100 000000010101 000000010110 000000010111 000000011100 000000011101 000000011110 000000011111";
/** Two-dimensional modes: how far a1 stands right of b1, or pass and horizontal. */
const MODES: Readonly<Record<string, number | "pass" | "across">> = {
  "1": 0,
  "011": 1,
  "000011": 2,
  "0000011": 3,
  "010": -1,
  "000010": -2,
  "0000010": -3,
  "0001": "pass",
  "001": "across",
};

/** A code's value by its length and bits: `1 << length | bits`. */
type Codes<V> = ReadonlyMap<number, V>;
const keyed = (code: string): number => Number.parseInt(`1${code}`, 2);

const runs = (codes: string): Codes<number> =>
  new Map([
    ...codes.split(" ").map((c, i) => [keyed(c), i < 64 ? i : (i - 63) * 64] as const),
    ...LONG.split(" ").map((c, i) => [keyed(c), 1792 + i * 64] as const),
  ]);
const RUNS = [runs(WHITE), runs(BLACK)] as const;
const MODE: Codes<number | "pass" | "across"> = new Map(Object.entries(MODES).map(([c, v]) => [keyed(c), v]));

const LONGEST = 13;

class Bits {
  at = 0;
  readonly b: Uint8Array;
  constructor(b: Uint8Array) {
    this.b = b;
  }
  get done(): boolean {
    return this.at >= this.b.length * 8;
  }
  peek(i: number): number {
    const p = this.at + i;
    return ((this.b[p >> 3] ?? 0) >> (7 - (p & 7))) & 1;
  }
  /** The next code of `codes`, or null, with nothing read, when none starts here. */
  code<V>(codes: Codes<V>): V | null {
    let key = 1;
    for (let n = 1; n <= LONGEST; n++) {
      key = (key << 1) | this.peek(n - 1);
      const v = codes.get(key);
      if (v !== undefined) {
        this.at += n;
        return v;
      }
    }
    return null;
  }
  /** Past an end-of-line code, eleven zeros or more and a one, when one starts here. */
  endOfLine(): boolean {
    let n = 0;
    while (this.at + n < this.b.length * 8 && this.peek(n) === 0) n++;
    if (n < 11 || this.at + n >= this.b.length * 8) return false;
    this.at += n + 1;
    return true;
  }
  align(): void {
    this.at = (this.at + 7) & ~7;
  }
}

/** One run of a colour: make-up codes, then the code that ends it; null where the data does not read. */
function run(bits: Bits, colour: 0 | 1): number | null {
  let length = 0;
  for (;;) {
    const n = bits.code(RUNS[colour]);
    if (n === null) return null;
    length += n;
    if (n < 64) return length;
  }
}

/** Where a row's colour changes, from its first black pixel on. */
type Changes = number[];

function rowAcross(bits: Bits, w: number): Changes | null {
  const out: Changes = [];
  let colour: 0 | 1 = 0;
  for (let x = 0; x < w; colour = colour === 0 ? 1 : 0) {
    const n = run(bits, colour);
    if (n === null) return null;
    x = Math.min(w, x + n);
    out.push(x);
  }
  return out;
}

/** The first change of the row above right of `a0` that ends a run of `colour`: T.4's b1, as an index near the last one. */
function above(ref: Changes, a0: number, colour: 0 | 1, last: number): number {
  let i = Math.max(0, last - 4);
  if (i % 2 !== colour) i++;
  while (i < ref.length && (ref[i] ?? 0) <= a0) i += 2;
  return i;
}

function rowAgainst(bits: Bits, ref: Changes, w: number): Changes | null {
  const out: Changes = [];
  let a0 = -1;
  let colour: 0 | 1 = 0;
  let near = 0;
  while (a0 < w) {
    const mode = bits.code(MODE);
    if (mode === null) return null;
    near = above(ref, a0, colour, near);
    if (mode === "pass") a0 = ref[near + 1] ?? w;
    else if (mode === "across") {
      const first = run(bits, colour);
      const second = first === null ? null : run(bits, colour === 0 ? 1 : 0);
      if (first === null || second === null) return null;
      const a1 = Math.min(w, Math.max(0, a0) + first);
      a0 = Math.min(w, a1 + second);
      out.push(a1, a0);
    } else {
      a0 = Math.min(w, Math.max(0, (ref[near] ?? w) + mode));
      out.push(a0);
      colour = colour === 0 ? 1 : 0;
    }
  }
  return out;
}

function paint(row: Uint8Array, changes: Changes, w: number): void {
  for (let i = 0; i < changes.length; i += 2)
    for (let x = changes[i] ?? w; x < (changes[i + 1] ?? w); x++) row[x >> 3] = (row[x >> 3] ?? 0) | (0x80 >> (x & 7));
}

export interface Fax {
  readonly w: number;
  readonly h: number;
  /** rows: TIFF's compression 2, each row on a byte of its own; group3 with `mixed` rows of both kinds; group4. */
  readonly as: "rows" | "group3" | "group4";
  readonly mixed: boolean;
}

/** The next row, or null at the end of the data or where it does not read. */
function nextRow(bits: Bits, ref: Changes, f: Fax): Changes | null {
  if (f.as === "group4") return rowAgainst(bits, ref, f.w);
  if (f.as === "rows") {
    bits.align();
    return rowAcross(bits, f.w);
  }
  bits.endOfLine();
  if (!f.mixed) return rowAcross(bits, f.w);
  const across = bits.peek(0) === 1;
  bits.at++;
  return across ? rowAcross(bits, f.w) : rowAgainst(bits, ref, f.w);
}

/** `h` rows of ceil(w / 8) bytes; rows the data ends before stay white, and `cut` says so. */
export function faxRows(data: Uint8Array, f: Fax): { readonly rows: Uint8Array; readonly cut: boolean } {
  const stride = Math.ceil(f.w / 8);
  const rows = new Uint8Array(stride * f.h);
  const bits = new Bits(data);
  let ref: Changes = [];
  for (let y = 0; y < f.h; y++) {
    const row = bits.done ? null : nextRow(bits, ref, f);
    if (row === null) {
      if (y === 0) throw new Unread("is damaged: its fax data does not read");
      return { rows, cut: true };
    }
    paint(rows.subarray(y * stride, (y + 1) * stride), row, f.w);
    ref = row;
  }
  return { rows, cut: false };
}
