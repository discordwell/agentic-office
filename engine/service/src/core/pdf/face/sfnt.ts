// A font file's tables (OpenType 1.9): TrueType or OpenType outlines, one font or one of a collection. What a PDF needs
// of it: which glyph draws a character, how far it advances, its names, its style, and whether it may be embedded.
export class Bytes {
  readonly data: Uint8Array;
  constructor(data: Uint8Array) {
    this.data = data;
  }
  get length(): number {
    return this.data.length;
  }
  u8(at: number): number {
    return this.data[at] ?? 0;
  }
  u16(at: number): number {
    return (this.u8(at) << 8) | this.u8(at + 1);
  }
  i16(at: number): number {
    const n = this.u16(at);
    return n > 0x7fff ? n - 0x10000 : n;
  }
  u32(at: number): number {
    return ((this.u16(at) << 16) | this.u16(at + 2)) >>> 0;
  }
  part(from: number, to: number): Uint8Array {
    return this.data.subarray(from, to);
  }
}

/** Where each table of a font starts and how long it is, by its tag. */
export type Tables = ReadonlyMap<string, { readonly at: number; readonly length: number }>;

const COLLECTION = 0x74746366;
const FLAVOURS: ReadonlySet<number> = new Set([0x00010000, 0x4f54544f, 0x74727565]);

/** Where each font of a file starts: one, or each of a collection's; none in a file that is no font. */
export function fontStarts(head: Bytes): number[] {
  if (head.u32(0) === COLLECTION)
    return Array.from({ length: Math.min(head.u32(8), 64) }, (_, k) => head.u32(12 + 4 * k));
  return FLAVOURS.has(head.u32(0)) ? [0] : [];
}

/** The tables of the font whose directory `dir` holds from `from` on. */
export function tablesOf(dir: Bytes, from: number): Tables {
  const out = new Map<string, { at: number; length: number }>();
  for (let k = 0; k < dir.u16(from + 4); k++) {
    const r = from + 12 + 16 * k;
    out.set(String.fromCharCode(...dir.part(r, r + 4)), { at: dir.u32(r + 8), length: dir.u32(r + 12) });
  }
  return out;
}

export interface FaceNames {
  /** The family's names in every language the font gives, with its full and its PostScript names. */
  readonly all: readonly string[];
  readonly family: string;
  readonly postscript: string;
}

const utf16 = (b: Uint8Array): string => new TextDecoder("utf-16be").decode(b);

/** The names of a `name` table: families (1, 16), full names (4) and the PostScript name (6). */
export function namesOf(t: Bytes): FaceNames {
  const found: { id: number; text: string; english: boolean }[] = [];
  const strings = t.u16(4);
  for (let k = 0; k < t.u16(2); k++) {
    const r = 6 + 12 * k;
    const [platform, language, id] = [t.u16(r), t.u16(r + 4), t.u16(r + 6)];
    if (![1, 4, 6, 16].includes(id) || (platform !== 0 && platform !== 3 && !(platform === 1 && language === 0))) continue;
    const from = strings + t.u16(r + 10);
    const raw = t.part(from, from + t.u16(r + 8));
    const text = platform === 1 ? new TextDecoder("latin1").decode(raw) : utf16(raw);
    found.push({ id, text: text.replace(/\0/gu, "").trim(), english: platform !== 3 || language === 0x409 });
  }
  const one = (id: number): string => (found.find((n) => n.id === id && n.english) ?? found.find((n) => n.id === id))?.text ?? "";
  return {
    all: [...new Set(found.map((n) => n.text))].filter((n) => n !== ""),
    family: one(16) || one(1),
    postscript: one(6).replace(/[^!-~]|[[\](){}<>/%]/gu, "") || "Font",
  };
}

export interface FaceStyle {
  readonly weight: number;
  readonly italic: boolean;
  readonly serif: boolean;
  readonly fixed: boolean;
  /** Its licence lets a document hold it, or a part of it (OS/2 fsType). */
  readonly embeds: boolean;
}

/** A font's style from its OS/2 and post tables. */
export function styleOf(os2: Bytes, post: Bytes): FaceStyle {
  const type = os2.u16(8);
  const [kind, serif, proportion] = [os2.u8(32), os2.u8(33), os2.u8(35)];
  return {
    weight: os2.u16(4),
    italic: (os2.u16(62) & 1) !== 0 || post.i16(4) !== 0,
    // PANOSE: a Latin text face whose serif style is one of those with serifs.
    serif: kind === 2 && serif >= 2 && serif <= 10,
    fixed: post.u32(12) !== 0 || (kind === 2 && proportion === 9),
    // Restricted, no part of it, or its pictures alone: not to be embedded as a part.
    embeds: (type & 0x000e) !== 0x0002 && (type & 0x0300) === 0,
  };
}

/** The glyph a `cmap` table gives each character, 0 for none. */
export function glyphMap(t: Bytes): (code: number) => number {
  const subtables = Array.from({ length: t.u16(2) }, (_, k) => {
    const r = 4 + 8 * k;
    const at = t.u32(r + 4);
    return { platform: t.u16(r), encoding: t.u16(r + 2), at, format: t.u16(at) };
  }).filter((s) => (s.platform === 3 && (s.encoding === 1 || s.encoding === 10)) || s.platform === 0);
  const full = subtables.find((s) => s.format === 12);
  const basic = subtables.find((s) => s.format === 4);
  if (full !== undefined) return (code) => inGroups(t, full.at, code) || (basic === undefined ? 0 : inSegments(t, basic.at, code));
  return basic === undefined ? () => 0 : (code) => inSegments(t, basic.at, code);
}

/** Format 12: groups of characters in a row whose glyphs are in a row. */
function inGroups(t: Bytes, at: number, code: number): number {
  let [lo, hi] = [0, t.u32(at + 12) - 1];
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    const g = at + 16 + 12 * mid;
    if (code < t.u32(g)) hi = mid - 1;
    else if (code > t.u32(g + 4)) lo = mid + 1;
    else return t.u32(g + 8) + code - t.u32(g);
  }
  return 0;
}

/** Format 4: segments of the basic plane, each a shift or a list of its glyphs. */
function inSegments(t: Bytes, at: number, code: number): number {
  if (code > 0xffff) return 0;
  const n = t.u16(at + 6) / 2;
  let [lo, hi] = [0, n - 1];
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (t.u16(at + 14 + 2 * mid) < code) lo = mid + 1;
    else hi = mid;
  }
  const [start, delta, range] = [at + 16 + 2 * n + 2 * lo, at + 16 + 4 * n + 2 * lo, at + 16 + 6 * n + 2 * lo];
  if (code < t.u16(start) || code > t.u16(at + 14 + 2 * lo)) return 0;
  const offset = t.u16(range);
  if (offset === 0) return (code + t.u16(delta)) & 0xffff;
  const glyph = t.u16(range + offset + 2 * (code - t.u16(start)));
  return glyph === 0 ? 0 : (glyph + t.u16(delta)) & 0xffff;
}

/** What a face says of itself for the lines it sets, in thousandths of an em. */
export interface FaceMeasures {
  readonly box: readonly [number, number, number, number];
  readonly ascent: number;
  readonly descent: number;
  readonly capital: number;
  readonly angle: number;
}

/** One font of a file, its tables read as they are asked for. */
export class Sfnt {
  private readonly file: Bytes;
  readonly tables: Tables;
  readonly unitsPerEm: number;
  readonly glyphs: number;
  readonly glyphOf: (code: number) => number;
  private readonly hmtx: Bytes;
  private readonly metrics: number;
  constructor(file: Uint8Array, start: number) {
    this.file = new Bytes(file);
    this.tables = tablesOf(this.file, start);
    this.unitsPerEm = this.table("head").u16(18) || 1000;
    this.glyphs = this.table("maxp").u16(4);
    this.hmtx = this.table("hmtx");
    this.metrics = Math.max(1, this.table("hhea").u16(34));
    this.glyphOf = glyphMap(this.table("cmap"));
  }
  table(tag: string): Bytes {
    const t = this.tables.get(tag);
    return new Bytes(t === undefined ? new Uint8Array() : this.file.part(t.at, t.at + t.length));
  }
  /** Outlines ao embeds a part of: TrueType's or CFF's, set for one weight; a variable font's stand at its default. */
  get outlines(): "truetype" | "cff" | null {
    if (this.tables.has("CFF ")) return "cff";
    return this.tables.has("glyf") && this.tables.has("loca") ? "truetype" : null;
  }
  /** A glyph's advance and left bearing, in the font's units. */
  advance(glyph: number): { readonly width: number; readonly bearing: number } {
    const long = Math.min(glyph, this.metrics - 1);
    const bearing = glyph < this.metrics ? 4 * glyph + 2 : 4 * this.metrics + 2 * (glyph - this.metrics);
    return { width: this.hmtx.u16(4 * long), bearing: this.hmtx.i16(bearing) };
  }
  measures(): FaceMeasures {
    const [head, os2, hhea, post] = [this.table("head"), this.table("OS/2"), this.table("hhea"), this.table("post")];
    const em = (n: number): number => Math.round((n * 1000) / this.unitsPerEm);
    const typo = os2.length >= 74 && os2.i16(68) > 0;
    return {
      box: [em(head.i16(36)), em(head.i16(38)), em(head.i16(40)), em(head.i16(42))],
      ascent: em(typo ? os2.i16(68) : hhea.i16(4)),
      descent: em(typo ? os2.i16(70) : hhea.i16(6)),
      capital: os2.length >= 90 && os2.i16(88) > 0 ? em(os2.i16(88)) : 700,
      angle: post.i16(4),
    };
  }
}
