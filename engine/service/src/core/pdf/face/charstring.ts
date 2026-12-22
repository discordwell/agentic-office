// A CFF glyph's program (Adobe Technical Note 5177, Type 2 charstrings) written out whole: each subroutine it calls set
// where the call was, so the glyph stands without the font's subroutines, of which a large font has tens of thousands.
import { Bytes } from "./sfnt.ts";

export interface Subroutines {
  readonly global: readonly Uint8Array[];
  readonly local: readonly Uint8Array[];
}

const bias = (count: number): number => (count < 1240 ? 107 : count < 33900 ? 1131 : 32768);

/** How long the number that starts with byte `b` is, 0 for an operator. */
function numberLength(b: number): number {
  if (b === 28) return 3;
  if (b === 255) return 5;
  return b < 32 ? 0 : b < 247 ? 1 : 2;
}
function numberAt(c: Bytes, at: number): number {
  const b = c.u8(at);
  if (b === 28) return c.i16(at + 1);
  if (b === 255) return c.i16(at + 1) + c.u16(at + 3) / 65536;
  if (b < 247) return b - 139;
  return b < 251 ? (b - 247) * 256 + c.u8(at + 1) + 108 : -(b - 251) * 256 - c.u8(at + 1) - 108;
}

/** Whether a glyph's program calls a subroutine. */
export function callsAny(program: Uint8Array): boolean {
  for (let at = 0; at < program.length;) {
    const op = program[at] ?? 0;
    const length = numberLength(op);
    if (length === 0 && (op === CALL_LOCAL || op === CALL_GLOBAL)) return true;
    at += Math.max(1, length);
  }
  return false;
}

/** How many numbers each two-byte arithmetic operator leaves more, or fewer, than it takes. */
const ARITHMETIC: ReadonlyMap<number, number> = new Map([
  [3, -1], [4, -1], [5, 0], [9, 0], [10, -1], [11, -1], [12, -1], [14, 0], [15, -1], [18, -1], [20, -2], [21, 0],
  [22, -3], [23, 1], [24, -1], [26, 0], [27, 1], [28, 0], [29, 0], [30, -2],
]);
const [CALL_LOCAL, RETURN, ESCAPE, END, HINT_MASK, COUNTER_MASK, CALL_GLOBAL] = [10, 11, 12, 14, 19, 20, 29];
const STEMS: ReadonlySet<number> = new Set([1, 3, 18, 23]);
const DEEPEST = 10;

/** A program this cannot write out: it breaks the format, or draws an accent the old way, by another font's codes. */
class Unread extends Error {}

class Flat {
  readonly out: Uint8Array[] = [];
  private count = 0;
  private stems = 0;
  private ended = false;
  private readonly subs: Subroutines;
  constructor(subs: Subroutines) {
    this.subs = subs;
  }

  private called(list: readonly Uint8Array[], number: Uint8Array | undefined, depth: number): void {
    const sub = number === undefined || numberLength(number[0] ?? 0) === 0 ? undefined : list[numberAt(new Bytes(number), 0) + bias(list.length)];
    if (sub === undefined || depth >= DEEPEST) throw new Unread();
    this.out.pop();
    this.count--;
    this.run(sub, depth + 1);
  }

  /** The bytes of an operator at `at`, with the mask that follows a hint mask; the count it leaves of its numbers. */
  private operator(c: Bytes, at: number): number {
    const op = c.u8(at);
    if (op === ESCAPE) {
      const left = ARITHMETIC.get(c.u8(at + 1));
      this.count = left === undefined ? 0 : this.count + left;
      return 2;
    }
    if (op === END && this.count >= 4) throw new Unread();
    if (STEMS.has(op) || op === HINT_MASK || op === COUNTER_MASK) this.stems += this.count >> 1;
    this.count = 0;
    return op === HINT_MASK || op === COUNTER_MASK ? 1 + ((this.stems + 7) >> 3) : 1;
  }

  run(data: Uint8Array, depth: number): void {
    const c = new Bytes(data);
    for (let at = 0; at < c.length && !this.ended;) {
      const op = c.u8(at);
      const number = numberLength(op);
      if (op === RETURN) return;
      if (number === 0 && (op === CALL_LOCAL || op === CALL_GLOBAL)) {
        this.called(op === CALL_LOCAL ? this.subs.local : this.subs.global, this.out.at(-1), depth);
        at++;
        continue;
      }
      const length = number === 0 ? this.operator(c, at) : number;
      if (number > 0) this.count++;
      this.out.push(c.part(at, at + length));
      at += length;
      this.ended = op === END && number === 0;
    }
  }
}

/** The glyph's program with its subroutines in place; null where it cannot be written so. */
export function flatProgram(program: Uint8Array, subs: Subroutines): Uint8Array | null {
  const flat = new Flat(subs);
  try {
    flat.run(program, 0);
  } catch (e) {
    if (e instanceof Unread) return null;
    throw e;
  }
  const out = new Uint8Array(flat.out.reduce((n, p) => n + p.length, 0));
  let at = 0;
  for (const p of flat.out) {
    out.set(p, at);
    at += p.length;
  }
  return out;
}
