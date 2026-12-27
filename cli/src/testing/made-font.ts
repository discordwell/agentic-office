// A font made up for ao's tests, as a file of its own: each letter a solid box whose width and height tell it from
// the letters beside it, in TrueType or CFF outlines, the CFF ones drawn through a subroutine of the font and one of
// its own as most fonts' are; with as many glyphs more as a test asks, which no letter names.

const u16 = (n: number): number[] => [(n >> 8) & 0xff, n & 0xff];
const u32 = (n: number): number[] => [...u16(n >>> 16), ...u16(n & 0xffff)];
const text = (s: string): number[] => [...s].map((c) => c.charCodeAt(0));

export interface MadeFont {
  readonly family: string;
  readonly letters: string;
  readonly outlines: "truetype" | "cff";
  /** Glyphs no letter names. */
  readonly spare?: number;
  /** The CFF outlines numbered as a font of many characters has them: the first letter's number, the next ones on from it. */
  readonly numbered?: number;
  /** Each letter of the CFF outlines drawn whole by a subroutine of its own, so its program is one call. */
  readonly called?: boolean;
  /** The letters the TrueType outlines leave without a shape. */
  readonly empty?: string;
  /** Whether the TrueType outlines have a shape for a letter that the font lacks. */
  readonly boxed?: boolean;
  /** Those whose box stands a letter's width further back, over the one before. */
  readonly back?: string;
}
/** The box a letter is, by its place among the font's letters: its width and height in thousandths of an em. */
export const boxOf = (k: number): { readonly wide: number; readonly high: number } => ({
  wide: 200 + 50 * (k % 12),
  high: 300 + 60 * (k % 8),
});
export const advanceOf = (letter: string): number => (letter.charCodeAt(0) > 0x2000 ? 1000 : 700);
const LEFT = 60;

function glyphData(k: number, left: number): number[] {
  const { wide, high } = boxOf(k);
  return [
    ...u16(1), ...u16(left), ...u16(0), ...u16(left + wide), ...u16(high),
    ...u16(3), ...u16(0), 1, 1, 1, 1,
    ...[left, 0, wide, 0].flatMap(u16), ...[0, high, 0, -high].flatMap(u16),
  ];
}

/** An INDEX of a CFF table, its offsets four bytes each. */
function index(items: readonly (readonly number[])[]): number[] {
  if (items.length === 0) return u16(0);
  let at = 1;
  const offsets = [at, ...items.map((i) => (at += i.length))];
  return [...u16(items.length), 4, ...offsets.flatMap(u32), ...items.flat()];
}
const short = (n: number): number[] => [28, ...u16(n)];
const long = (n: number): number[] => [29, ...u32(n)];

/** The table of a font named by its glyphs' names, which count as the standard strings do, or numbered from `first`. */
function cff(count: number, advances: readonly number[], first: number | null, called: boolean): number[] {
  const [rmoveto, hlineto, callsubr, back, end, callgsubr] = [21, 6, 10, 11, 14, 29];
  const programs = Array.from({ length: count }, (_, g) => {
    if (g === 0) return [end];
    if (called) return [...short(g - 107), callgsubr, end];
    const { wide, high } = boxOf(g - 1);
    return [
      ...short((advances[g] ?? 0) - 500), ...short(LEFT), ...short(0), ...short(-107), callgsubr,
      ...short(wide), ...short(high), ...short(-wide), ...short(-107), callsubr, end,
    ];
  });
  const head = [1, 0, 4, 4, ...index([text("Made")])];
  const whole = Array.from({ length: called ? count - 1 : 0 }, (_, k) => {
    const { wide, high } = boxOf(k);
    return [...short(LEFT), ...short(0), rmoveto, ...short(wide), ...short(high), ...short(-wide), hlineto, back];
  });
  const strings = [...index(first === null ? [] : [text("Adobe"), text("Identity")]), ...index([[rmoveto, back], ...whole])];
  const charset = [2, ...u16(first ?? 1), ...u16(count - 2)];
  const glyphs = index(programs);
  // The default width is none's; 500 is what each program's own width is told from; the subroutines follow at once.
  const priv = [...short(0), 20, ...short(500), 21, ...short(12), 19];
  const priv12 = [...priv, ...Array<number>(12 - priv.length).fill(139)];
  const locals = index([[hlineto, back]]);
  const set = (at: number): number[] => [...long(priv12.length), ...long(at + charset.length + glyphs.length), 18];
  // Behind the outlines a numbered font has its one set of private values, and which glyphs use it: all.
  const sets = (at: number): number[] => (first === null ? [] : index([set(at)]));
  const all = first === null ? [] : [3, ...u16(1), ...u16(0), 0, ...u16(count)];
  const behind = (at: number): number => at + charset.length + glyphs.length + priv12.length + locals.length;
  const top = (at: number): number[] => [
    ...(first === null ? [] : [...long(391), ...long(392), ...long(0), 12, 30]),
    ...long(at), 15,
    ...long(at + charset.length), 17,
    ...(first === null ? set(at) : [...long(behind(at)), 12, 36, ...long(behind(at) + sets(at).length), 12, 37]),
  ];
  const at = head.length + index([top(0)]).length + strings.length;
  return [...head, ...index([top(at)]), ...strings, ...charset, ...glyphs, ...priv12, ...locals, ...sets(at), ...all];
}

function nameTable(family: string): number[] {
  const names = [[1, family], [2, "Regular"], [4, family], [6, family.replaceAll(" ", "")]] as const;
  let at = 0;
  const strings = names.map(([, s]) => [...s].flatMap((c) => u16(c.charCodeAt(0))));
  const rows = names.flatMap(([id], k) => {
    const row = [3, 1, 0x409, id, strings[k]?.length ?? 0, at].flatMap(u16);
    at += strings[k]?.length ?? 0;
    return row;
  });
  return [...u16(0), ...u16(names.length), ...u16(6 + rows.length), ...rows, ...strings.flat()];
}

export function madeFont(f: MadeFont): Uint8Array {
  const letters = [...new Set([...f.letters, " "])].sort((a, b) => (a.codePointAt(0) ?? 0) - (b.codePointAt(0) ?? 0));
  const count = 1 + letters.length + (f.spare ?? 0);
  const advances = Array.from({ length: count }, (_, g) => (g === 0 ? 500 : advanceOf(letters[g - 1] ?? "一")));
  const groups = letters.flatMap((c, k) => [...u32(c.codePointAt(0) ?? 0), ...u32(c.codePointAt(0) ?? 0), ...u32(k + 1)]);
  const blank = letters.indexOf(" ") + 1;
  const has = (list: string | undefined, g: number): boolean => list?.includes(letters[g - 1] ?? "none") === true;
  const outlines = Array.from({ length: count }, (_, g) => ((g === 0 && f.boxed !== true) || g === blank || has(f.empty, g) ? [] : glyphData(g - 1, has(f.back, g) ? LEFT - 700 : LEFT)));
  let at = 0;
  const loca = [0, ...outlines.map((o) => (at += o.length))].flatMap(u32);
  const tables: [string, number[]][] = [
    ...(f.outlines === "cff" ? [["CFF ", cff(count, advances, f.numbered ?? null, f.called === true)] as [string, number[]]] : []),
    ["OS/2", [...u16(4), ...u16(700), ...u16(400), ...u16(5), ...u16(0), ...Array<number>(58).fill(0), ...u16(880), ...u16(-120), ...Array<number>(24).fill(0)]],
    ["cmap", [...u16(0), ...u16(1), ...u16(3), ...u16(10), ...u32(12), ...u16(12), ...u16(0), ...u32(16 + groups.length), ...u32(0), ...u32(letters.length), ...groups]],
    ...(f.outlines === "truetype" ? [["glyf", outlines.flat()] as [string, number[]]] : []),
    ["head", [...u32(0x10000), ...u32(0x10000), ...u32(0), ...u32(0x5f0f3cf5), ...u16(0), ...u16(1000), ...Array<number>(16).fill(0), ...u16(0), ...u16(0), ...u16(1000), ...u16(900), ...u16(0), ...u16(8), ...u16(2), ...u16(1), ...u16(0)]],
    ["hhea", [...u32(0x10000), ...u16(880), ...u16(-120), ...Array<number>(26).fill(0), ...u16(count)]],
    ["hmtx", advances.flatMap((a) => [...u16(a), ...u16(LEFT)])],
    ...(f.outlines === "truetype" ? [["loca", loca] as [string, number[]]] : []),
    ["maxp", [...u32(0x10000), ...u16(count), ...u16(4), ...u16(1), ...Array<number>(22).fill(0)]],
    ["name", nameTable(f.family)],
    ["post", [...u32(0x30000), ...Array<number>(28).fill(0)]],
  ];
  let from = 12 + 16 * tables.length;
  const rows = tables.flatMap(([tag, data]) => {
    const row = [...text(tag), ...u32(0), ...u32(from), ...u32(data.length)];
    from += data.length + ((4 - (data.length % 4)) % 4);
    return row;
  });
  const out = [...(f.outlines === "cff" ? text("OTTO") : u32(0x10000)), ...u16(tables.length), ...u16(0), ...u16(0), ...u16(0), ...rows];
  for (const [, data] of tables) {
    for (const b of data) out.push(b);
    while (out.length % 4 !== 0) out.push(0);
  }
  return Uint8Array.from(out, (n) => n & 0xff);
}
