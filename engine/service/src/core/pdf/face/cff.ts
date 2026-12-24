// A part of a CFF font (Adobe Technical Note 5176), written as a CID-keyed one: the glyphs asked for, in the order
// asked, whose CIDs are their own numbers. A reader that looks a CID up in the font's list of characters and one that
// takes it for the glyph's number then draw the same glyph.
import type { Glyphs } from "./agree.ts";
import { callsAny, flatProgram } from "./charstring.ts";
import { Bytes } from "./sfnt.ts";

/** An INDEX: its items, and where it ends. */
function indexAt(b: Bytes, at: number): { readonly items: Uint8Array[]; readonly end: number } {
  const count = b.u16(at);
  if (count === 0) return { items: [], end: at + 2 };
  const size = b.u8(at + 2);
  const offset = (k: number): number => {
    let n = 0;
    for (let i = 0; i < size; i++) n = n * 256 + b.u8(at + 3 + k * size + i);
    return n;
  };
  const from = at + 2 + (count + 1) * size;
  const items = Array.from({ length: count }, (_, k) => b.part(from + offset(k), from + offset(k + 1)));
  return { items, end: from + offset(count) };
}

const number32 = (n: number, size: number): number[] => Array.from({ length: size }, (_, k) => (n >>> (8 * (size - 1 - k))) & 255);

function indexOf(items: readonly Uint8Array[]): Uint8Array {
  if (items.length === 0) return new Uint8Array(2);
  const total = items.reduce((n, i) => n + i.length, 1);
  const size = total < 0x100 ? 1 : total < 0x10000 ? 2 : total < 0x1000000 ? 3 : 4;
  const head = [...number32(items.length, 2), size, ...number32(1, size)];
  let end = 1;
  for (const i of items) head.push(...number32((end += i.length), size));
  return joined([Uint8Array.from(head), ...items]);
}

function joined(parts: readonly Uint8Array[]): Uint8Array {
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let at = 0;
  for (const p of parts) {
    out.set(p, at);
    at += p.length;
  }
  return out;
}

/** A DICT: each operator with the bytes of its operands, and what they say. */
interface Entry {
  readonly raw: Uint8Array;
  readonly values: readonly number[];
}
type Dict = ReadonlyMap<number, Entry>;
const ESCAPED = 0x0c00;

/** An operand's length, and its value where it is a whole number; a real's value is not needed. */
function operandAt(b: Bytes, at: number): { readonly length: number; readonly value: number } {
  const c = b.u8(at);
  if (c === 28) return { length: 3, value: b.i16(at + 1) };
  if (c === 29) return { length: 5, value: b.u32(at + 1) | 0 };
  if (c === 30) {
    let end = at + 1;
    while (end < b.length && (b.u8(end) & 15) !== 15 && b.u8(end) >> 4 !== 15) end++;
    return { length: end + 1 - at, value: Number.NaN };
  }
  if (c < 247) return { length: 1, value: c - 139 };
  return { length: 2, value: c < 251 ? (c - 247) * 256 + b.u8(at + 1) + 108 : -(c - 251) * 256 - b.u8(at + 1) - 108 };
}

function dictOf(data: Uint8Array): Dict {
  const b = new Bytes(data);
  const out = new Map<number, Entry>();
  let [from, values]: [number, number[]] = [0, []];
  for (let at = 0; at < b.length;) {
    const c = b.u8(at);
    if (c > 27) {
      const { length, value } = operandAt(b, at);
      values.push(value);
      at += length;
      continue;
    }
    const op = c === 12 ? ESCAPED | b.u8(at + 1) : c;
    out.set(op, { raw: b.part(from, at), values });
    at += c === 12 ? 2 : 1;
    [from, values] = [at, []];
  }
  return out;
}

const [CHARSET, ENCODING, CHARSTRINGS, PRIVATE, SUBRS] = [15, 16, 17, 18, 19];
const [CHARSTRING_TYPE, FONT_MATRIX, ROS, CID_COUNT, FD_ARRAY, FD_SELECT] = [0x0c06, 0x0c07, 0x0c1e, 0x0c22, 0x0c24, 0x0c25];
/** Operators that name a string of the font's, which the part has none of. */
const NAMING: ReadonlySet<number> = new Set([0, 1, 2, 3, 4, 13, 14, 0x0c00, 0x0c15, 0x0c16, 0x0c26, 0x0c1f, 0x0c20, 0x0c21, 0x0c23]);

const operatorOf = (op: number): number[] => (op >= ESCAPED ? [12, op & 255] : [op]);
/** A whole number in five bytes whatever it is, so a DICT is as long before its offsets are known as after. */
const fixed = (n: number): number[] => [29, ...number32(n, 4)];
const entry = (op: number, ...values: readonly number[]): Uint8Array => Uint8Array.from([...values.flatMap(fixed), ...operatorOf(op)]);
const copied = (d: Dict, without: ReadonlySet<number>): Uint8Array[] =>
  [...d].flatMap(([op, e]) => (without.has(op) ? [] : [e.raw, Uint8Array.from(operatorOf(op))]));

/** A font's private values and its own subroutines. */
interface Private {
  readonly dict: Dict;
  readonly subrs: readonly Uint8Array[];
}
function privateOf(b: Bytes, d: Dict): Private {
  const [size = 0, at = 0] = d.get(PRIVATE)?.values ?? [];
  const dict = dictOf(b.part(at, at + size));
  const subrs = dict.get(SUBRS)?.values[0];
  return { dict, subrs: subrs === undefined ? [] : indexAt(b, at + subrs).items };
}

/** Which of a CID-keyed font's private sets each glyph uses. */
function selectAt(b: Bytes, at: number): (glyph: number) => number {
  if (b.u8(at) === 0) return (g) => b.u8(at + 1 + g);
  return (g) => {
    let [lo, hi] = [0, b.u16(at + 1) - 1];
    while (lo < hi) {
      const mid = (lo + hi + 1) >> 1;
      if (b.u16(at + 3 + 3 * mid) <= g) lo = mid;
      else hi = mid - 1;
    }
    return b.u8(at + 5 + 3 * lo);
  };
}

interface Part {
  readonly name: string;
  readonly top: Dict;
  readonly programs: readonly Uint8Array[];
  /** Each glyph's private set, and the sets. */
  readonly of: readonly number[];
  readonly sets: readonly { readonly dict: Dict; readonly private: Private }[];
}

/** The font of the part: its header, names, top values and glyphs, each where the top values say it is. */
function written(p: Part): Uint8Array {
  const n = p.programs.length;
  const header = Uint8Array.from([1, 0, 4, 4]);
  const names = indexOf([new TextEncoder().encode(p.name)]);
  const strings = indexOf(["Adobe", "Identity"].map((s) => new TextEncoder().encode(s)));
  const programs = indexOf(p.programs);
  const charset = n <= 1 ? Uint8Array.from([0]) : Uint8Array.from([2, ...number32(1, 2), ...number32(n - 2, 2)]);
  const runs = p.of.flatMap((set, g) => (g > 0 && set === p.of[g - 1] ? [] : [[...number32(g, 2), set]]));
  const select = Uint8Array.from([3, ...number32(runs.length, 2), ...runs.flat(), ...number32(n, 2)]);
  const privates = p.sets.map((s) => joined(copied(s.private.dict, new Set([SUBRS]))));
  const kept = p.top.get(FONT_MATRIX);
  const matrix = kept === undefined ? [] : [kept.raw, Uint8Array.from(operatorOf(FONT_MATRIX))];
  const top = (at: { charset: number; select: number; programs: number; sets: number }): Uint8Array =>
    indexOf([
      joined([
        // The names of the registry and the ordering are the part's own two strings, after CFF's 391.
        entry(ROS, 391, 392, 0),
        ...matrix,
        ...copied(p.top, new Set([...NAMING, CHARSET, ENCODING, CHARSTRINGS, PRIVATE, CHARSTRING_TYPE, FONT_MATRIX, ROS, CID_COUNT, FD_ARRAY, FD_SELECT])),
        entry(CID_COUNT, n),
        entry(CHARSET, at.charset),
        entry(FD_SELECT, at.select),
        entry(CHARSTRINGS, at.programs),
        entry(FD_ARRAY, at.sets),
      ]),
    ]);
  const none = indexOf([]);
  const start = [header, names, top({ charset: 0, select: 0, programs: 0, sets: 0 }), strings, none].reduce((s, x) => s + x.length, 0);
  const at = { charset: start, select: start + charset.length, programs: 0, sets: 0 };
  at.programs = at.select + select.length;
  const private0 = at.programs + programs.length;
  let next = private0;
  const sets = indexOf(
    p.sets.map((s, k) => {
      const size = privates[k]?.length ?? 0;
      const own = joined([...copied(s.dict, new Set([...NAMING, PRIVATE])), entry(PRIVATE, size, next)]);
      next += size;
      return own;
    }),
  );
  at.sets = next;
  return joined([header, names, top(at), strings, none, charset, select, programs, ...privates, sets]);
}

/** A charset's list (formats 0 to 2): each glyph's character, the missing-glyph sign's left out; and back. */
function charsetAt(b: Bytes, at: number, count: number): Map<number, number> {
  const out = new Map<number, number>();
  const format = b.u8(at);
  let [from, glyph] = [at + 1, 1];
  while (glyph < count && from < b.length) {
    const first = b.u16(from);
    const left = format === 0 ? 0 : format === 1 ? b.u8(from + 2) : b.u16(from + 2);
    for (let k = 0; k <= left && glyph < count; k++) out.set(first + k, glyph++);
    from += format === 0 ? 2 : format === 1 ? 3 : 4;
  }
  return out;
}

/** A glyph's program that draws nothing: its width at most, and its end; one as short may call a subroutine that draws it. */
const NOTHING = 6;

/** What a CFF font says of its glyphs; null for one that does not read. */
export function cffGlyphs(table: Uint8Array): Glyphs | null {
  const b = new Bytes(table);
  const [first] = indexAt(b, indexAt(b, b.u8(2)).end).items;
  if (b.u8(0) !== 1 || first === undefined) return null;
  const top = dictOf(first);
  const programs = indexAt(b, top.get(CHARSTRINGS)?.values[0] ?? 0).items;
  const charset = top.get(CHARSET)?.values[0] ?? 0;
  // The first three are lists every reader has by heart, which no font of numbered characters uses.
  const list = top.has(ROS) && charset > 2 ? charsetAt(b, charset, programs.length) : null;
  return {
    count: programs.length,
    blank: (g) => (programs[g]?.length ?? 0) < NOTHING && !callsAny(programs[g] ?? new Uint8Array()),
    ink: () => null,
    listed: list === null ? null : (cid) => list.get(cid),
  };
}

/** The CFF font holding `glyphs`, the first of them its missing-glyph sign; null where one cannot be written alone. */
export function cffPart(table: Uint8Array, glyphs: readonly number[], name: string): Uint8Array | null {
  const b = new Bytes(table);
  const [names, tops] = [indexAt(b, b.u8(2)), indexAt(b, indexAt(b, b.u8(2)).end)];
  const strings = indexAt(b, tops.end);
  const global = indexAt(b, strings.end).items;
  const [first] = tops.items;
  if (b.u8(0) !== 1 || names.items.length !== 1 || first === undefined) return null;
  const top = dictOf(first);
  const value = (op: number): number | undefined => top.get(op)?.values[0];
  const programs = indexAt(b, value(CHARSTRINGS) ?? 0).items;
  const keyed = top.has(ROS);
  const [array, select] = [value(FD_ARRAY), value(FD_SELECT)];
  if ((value(CHARSTRING_TYPE) ?? 2) !== 2 || (keyed && (array === undefined || select === undefined))) return null;
  const all = keyed
    ? indexAt(b, array ?? 0).items.map((d) => ({ dict: dictOf(d), private: privateOf(b, dictOf(d)) }))
    : [{ dict: new Map<number, Entry>(), private: privateOf(b, top) }];
  const setOf = keyed ? selectAt(b, select ?? 0) : () => 0;
  const used = [...new Set(glyphs.map(setOf))];
  const out: Uint8Array[] = [];
  for (const g of glyphs) {
    const program = programs[g];
    const flat = program === undefined ? null : flatProgram(program, { global, local: all[setOf(g)]?.private.subrs ?? [] });
    if (flat === null) return null;
    out.push(flat);
  }
  const sets = used.flatMap((k) => all[k] ?? []);
  return sets.length === used.length ? written({ name, top, programs: out, of: glyphs.map((g) => used.indexOf(setOf(g))), sets }) : null;
}
