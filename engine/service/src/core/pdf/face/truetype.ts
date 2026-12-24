// A part of a TrueType font: the glyphs asked for, numbered in the order asked, with the tables a PDF's embedded
// TrueType program needs (ISO 32000-1 9.9: glyf, head, hhea, hmtx, loca, maxp, and cvt, fpgm and prep where it has
// them). A glyph made of others brings them, numbered after those asked for.
import type { Glyphs } from "./agree.ts";
import { Bytes, type Sfnt, type Tables } from "./sfnt.ts";

/** The bits of a composite glyph's part (OpenType glyf). */
const [WORDS, SCALE, MORE, XY_SCALE, TWO_BY_TWO] = [0x0001, 0x0008, 0x0020, 0x0040, 0x0080];

/** Where a composite glyph names each of its parts. */
function partsAt(g: Bytes): number[] {
  if (g.length < 10 || g.i16(0) >= 0) return [];
  const out: number[] = [];
  for (let at = 10; at + 4 <= g.length;) {
    const flags = g.u16(at);
    out.push(at + 2);
    at += 4 + (flags & WORDS ? 4 : 2) + (flags & TWO_BY_TWO ? 8 : flags & XY_SCALE ? 4 : flags & SCALE ? 2 : 0);
    if ((flags & MORE) === 0) break;
  }
  return out;
}

const put16 = (to: Uint8Array, at: number, n: number): void => {
  to[at] = (n >> 8) & 255;
  to[at + 1] = n & 255;
};
const put32 = (to: Uint8Array, at: number, n: number): void => {
  put16(to, at, n >>> 16);
  put16(to, at + 2, n & 0xffff);
};

function checksum(data: Uint8Array): number {
  const b = new Bytes(data);
  let sum = 0;
  for (let k = 0; k < data.length; k += 4) sum = (sum + b.u32(k)) >>> 0;
  return sum;
}

/** The tables as one font file. */
function fileOf(tables: ReadonlyMap<string, Uint8Array>): Uint8Array {
  const list = [...tables].sort(([a], [b]) => (a < b ? -1 : 1));
  const power = Math.floor(Math.log2(list.length));
  const start = 12 + 16 * list.length;
  const out = new Uint8Array(list.reduce((n, [, t]) => n + ((t.length + 3) & ~3), start));
  put32(out, 0, 0x00010000);
  [list.length, 16 << power, power, 16 * list.length - (16 << power)].forEach((n, k) => put16(out, 4 + 2 * k, n));
  let at = start;
  list.forEach(([tag, t], k) => {
    const r = 12 + 16 * k;
    for (let c = 0; c < 4; c++) out[r + c] = tag.charCodeAt(c);
    out.set(t, at);
    [checksum(t), at, t.length].forEach((n, i) => put32(out, r + 4 + 4 * i, n));
    at += (t.length + 3) & ~3;
  });
  const head = list.slice(0, list.findIndex(([tag]) => tag === "head")).reduce((n, [, t]) => n + ((t.length + 3) & ~3), start);
  put32(out, head + 8, (0xb1b0afba - checksum(out)) >>> 0);
  return out;
}

const copyOf = (b: Bytes): Uint8Array => new Uint8Array(b.data);

/** What a TrueType program says of its glyphs; null for one without the tables that find them. */
export function trueTypeGlyphs(b: Bytes, tables: Tables): Glyphs | null {
  const [head, maxp, loca, glyf] = ["head", "maxp", "loca", "glyf"].map((t) => tables.get(t));
  if (head === undefined || maxp === undefined || loca === undefined || glyf === undefined) return null;
  const long = b.i16(head.at + 50) === 1;
  const start = (g: number): number => (long ? b.u32(loca.at + 4 * g) : 2 * b.u16(loca.at + 2 * g));
  const [count, em] = [b.u16(maxp.at + 4), b.u16(head.at + 18)];
  const blank = (g: number): boolean => start(g + 1) <= start(g);
  const edge = (g: number, at: number): number => (1000 * b.i16(glyf.at + start(g) + at)) / em;
  return { count, blank, ink: (g) => (g >= count || em === 0 || blank(g) ? null : [edge(g, 2), edge(g, 6)]), listed: null };
}

/** The font holding `glyphs`, the first of them its missing-glyph sign; null where a glyph is not in the file. */
export function trueTypePart(font: Sfnt, glyphs: readonly number[]): Uint8Array | null {
  const [glyf, loca] = [font.table("glyf"), font.table("loca")];
  const long = font.table("head").u16(50) !== 0;
  const at = (g: number): number => (long ? loca.u32(4 * g) : 2 * loca.u16(2 * g));
  const list = [...glyphs];
  const numbers = new Map<number, number>();
  list.forEach((g, k) => {
    if (!numbers.has(g)) numbers.set(g, k);
  });
  const outlines: Uint8Array[] = [];
  for (let k = 0; k < list.length; k++) {
    const g = list[k] ?? 0;
    if (g >= font.glyphs || at(g + 1) > glyf.length || at(g + 1) < at(g)) return null;
    const outline = new Uint8Array(glyf.part(at(g), at(g + 1)));
    const b = new Bytes(outline);
    for (const p of partsAt(b)) {
      const part = b.u16(p);
      if (!numbers.has(part)) numbers.set(part, list.push(part) - 1);
      put16(outline, p, numbers.get(part) ?? 0);
    }
    outlines.push(outline);
  }
  const padded = (n: number): number => (n + 3) & ~3;
  const data = new Uint8Array(outlines.reduce((n, o) => n + padded(o.length), 0));
  const places = new Uint8Array(4 * (list.length + 1));
  const widths = new Uint8Array(4 * list.length);
  let to = 0;
  outlines.forEach((o, k) => {
    data.set(o, to);
    to += padded(o.length);
    put32(places, 4 * (k + 1), to);
    const { width, bearing } = font.advance(list[k] ?? 0);
    put16(widths, 4 * k, width);
    put16(widths, 4 * k + 2, bearing & 0xffff);
  });
  const [head, hhea, maxp] = [copyOf(font.table("head")), copyOf(font.table("hhea")), copyOf(font.table("maxp"))];
  put32(head, 8, 0);
  put16(head, 50, 1);
  put16(hhea, 34, list.length);
  put16(maxp, 4, list.length);
  const kept = ["cvt ", "fpgm", "prep"].flatMap((t) => (font.tables.has(t) ? [[t, copyOf(font.table(t))] as const] : []));
  return fileOf(new Map([["glyf", data], ["head", head], ["hhea", hhea], ["hmtx", widths], ["loca", places], ["maxp", maxp], ...kept]));
}
