// A picture's pixels are the same whichever way its file packs them.
import { unzlibSync, zlibSync } from "fflate";
import { expect, test } from "vitest";
import { readPicture, type PageImage } from "./index.ts";

const [W, H] = [40, 12];
/** A picture with runs and with changes, a colour a pixel. */
const RGB = Array.from({ length: W * H }, (_, k) => (k % W < 12 ? [200, 60, 40] : [(k * 7) % 256, (k * k) % 251, 90]));

/** The colours a PDF would show, of rows with PNG's filter byte before each. */
function shown(p: PageImage | undefined): number[][] {
  if (p?.data.t !== "png_rows" || p.space.t === "cmyk") throw new Error("not rows of grey, colours or a palette");
  const { space, bits, w, h } = p;
  const each = space.t === "rgb" ? 3 : 1;
  const [stride, raw] = [Math.ceil((w * each * bits) / 8), unzlibSync(p.data.bytes)];
  const rows = Array.from({ length: h }, (_, y) => raw.slice(y * (stride + 1) + 1, (y + 1) * (stride + 1)));
  rows.forEach((row, y) => row.forEach((v, x) => {
    const left = x < Math.max(1, (each * bits) >> 3) ? 0 : (row[x - Math.max(1, (each * bits) >> 3)] ?? 0);
    row[x] = v + ([0, left, rows[y - 1]?.[x] ?? 0][raw[y * (stride + 1)] ?? 0] ?? Number.NaN);
  }));
  const sample = (row: Uint8Array | undefined, i: number): number => (bits === 16 ? (row?.[2 * i] ?? 0) : ((row?.[(i * bits) >> 3] ?? 0) >> (8 - bits - ((i * bits) % 8))) & (2 ** bits - 1));
  return rows.flatMap((row) => Array.from({ length: w }, (_, x) => {
    const v = Array.from({ length: each }, (_, k) => sample(row, x * each + k));
    return space.t === "indexed" ? [...space.rgb.subarray(3 * (v[0] ?? 0), 3 * (v[0] ?? 0) + 3)] : each === 1 ? [v[0] ?? 0, v[0] ?? 0, v[0] ?? 0] : v;
  }));
}
const read = (b: Uint8Array): number[][] => {
  const r = readPicture(b);
  if (!r.ok) throw new Error(r.why);
  return shown(r.pages[0]);
};

/** TIFF's LZW: codes of 9 bits and more, the highest bit first, each new run a code of its own. */
function lzw(b: Uint8Array): Uint8Array {
  let [bits, width] = ["100000000", 9];
  const codes = new Map(Array.from({ length: 256 }, (_, v) => [String.fromCharCode(v), v]));
  let run = "";
  const put = (): void => void (bits += (codes.get(run) ?? 0).toString(2).padStart(width, "0"));
  for (const ch of String.fromCharCode(...b)) {
    if (!codes.has(run + ch)) {
      put();
      codes.set(run + ch, codes.size + 2);
      if (codes.size + 2 >= 2 ** width) width++;
      run = "";
    }
    run += ch;
  }
  put();
  return Uint8Array.from(`${bits}${(257).toString(2).padStart(width, "0")}`.match(/.{1,8}/gu) ?? [], (s) => Number.parseInt(s.padEnd(8, "0"), 2));
}
const packBits = (b: Uint8Array): Uint8Array => Uint8Array.from([...b].flatMap((v, k) => (k % 3 === 0 && b[k + 1] === v && b[k + 2] === v ? [254, v] : k % 3 !== 0 && b[k - (k % 3)] === b[k - (k % 3) + 1] && b[k - (k % 3)] === b[k - (k % 3) + 2] ? [] : [0, v])));
const mirrored = (b: Uint8Array): Uint8Array => b.map((v) => Number.parseInt([...v.toString(2).padStart(8, "0")].reverse().join(""), 2));

/** A TIFF of the picture in strips of five rows, or of one plane each. */
function tiff({ coding = 1, pack = (b: Uint8Array): Uint8Array => b, little = true, bits = 8, left = false, planes = false, more = [] as [number, number][] }): Uint8Array {
  const wide = (v: number): number[] => (bits === 8 ? [v] : little ? [v, v] : [v, 0]);
  const runs = planes ? [0, 1, 2].map((c) => RGB.map((p) => [p[c] ?? 0])) : [0, 5, 10].map((y) => RGB.slice(y * W, (y + 5) * W));
  const strips = runs.map((px) => pack(Uint8Array.from(px.flatMap((p, k) => p.flatMap((v, c) => wide(left && k % W > 0 ? (v - (px[k - 1]?.[c] ?? 0)) & 255 : v))))));
  const tags: [number, number[]][] = [[256, [W]], [257, [H]], [258, [bits, bits, bits]], [259, [coding]], [262, [2]], [273, []], [277, [3]], [278, [planes ? H : 5]], [279, strips.map((s) => s.length)], [284, [planes ? 2 : 1]], ...(left ? [[317, [2]] as [number, number[]]] : []), ...more.map(([t, v]): [number, number[]] => [t, [v]])];
  tags.sort(([a], [b]) => a - b);
  const dir = 8 + 2 + 12 * tags.length + 4;
  const data = dir + 12 * tags.length;
  const out = new Uint8Array(data + strips.reduce((n, s) => n + s.length, 0));
  const v = new DataView(out.buffer);
  out.set(little ? [0x49, 0x49, 42, 0] : [0x4d, 0x4d, 0, 42]);
  v.setUint32(4, 8, little);
  v.setUint16(8, tags.length, little);
  let at = data;
  const places = strips.map((s) => {
    out.set(s, at);
    return (at += s.length) - s.length;
  });
  tags.forEach(([tag, had], k) => {
    const values = tag === 273 ? places : had;
    const e = 10 + 12 * k;
    v.setUint16(e, tag, little);
    v.setUint16(e + 2, 4, little);
    v.setUint32(e + 4, values.length, little);
    if (values.length > 1) v.setUint32(e + 8, dir + 12 * k, little);
    values.forEach((x, i) => v.setUint32((values.length > 1 ? dir + 12 * k : e + 8) + 4 * i, x, little));
  });
  return out;
}

test("a TIFF's pixels are read however they are packed: plain, in LZW, PackBits or Deflate, as differences, in planes, either byte or bit first", () => {
  const ways = {
    plain: tiff({}), "high byte first": tiff({ little: false }), "low bit first": tiff({ pack: mirrored, more: [[266, 2]] }),
    LZW: tiff({ coding: 5, pack: lzw }), "LZW of differences": tiff({ coding: 5, pack: lzw, left: true }), PackBits: tiff({ coding: 32773, pack: packBits }),
    "Deflate in planes": tiff({ coding: 8, pack: (b) => zlibSync(b), planes: true }), "16 bits of differences": tiff({ bits: 16, little: false, left: true }),
  };
  for (const [way, file] of Object.entries(ways)) expect([way, read(file)]).toEqual([way, RGB]);
});

test("a PNG's pixels are read in each depth, and what is clear in it is white", () => {
  const png = (type: number, bits: number, row: (y: number) => number[], more: Readonly<Record<string, number[]>> = {}): Uint8Array => {
    const chunk = (name: string, data: readonly number[]): number[] => [data.length >> 24, data.length >> 16, data.length >> 8, data.length, ...[...name].map((c) => c.charCodeAt(0)), ...data, 0, 0, 0, 0].map((v) => v & 255);
    return Uint8Array.from([137, 80, 78, 71, 13, 10, 26, 10, ...chunk("IHDR", [0, 0, 0, 4, 0, 0, 0, 2, bits, type, 0, 0, 0]), ...Object.entries(more).flatMap(([n, d]) => chunk(n, d)), ...chunk("IDAT", [...zlibSync(Uint8Array.from([0, 1].flatMap((y) => [0, ...row(y)])))]), ...chunk("IEND", [])]);
  };
  const grey = (...v: number[]): number[][] => [...v, ...v].map((x) => [x, x, x]);
  expect(read(png(0, 16, () => [0, 9, 80, 9, 160, 9, 255, 9]))).toEqual(grey(0, 80, 160, 255));
  expect(read(png(0, 2, () => [0b00011011], { tRNS: [0, 1] }))).toEqual(grey(0, 255, 170, 255));
  expect(read(png(4, 8, () => [0, 255, 100, 255, 100, 0, 0, 51]))).toEqual(grey(0, 100, 255, 204));
  const [red, clear] = [[200, 60, 40], [255, 255, 255]];
  expect(read(png(3, 4, () => [0x01, 0x10], { PLTE: [200, 60, 40, 9, 9, 9], tRNS: [255, 0] }))).toEqual([red, clear, clear, red, red, clear, clear, red]);
  expect(read(png(2, 8, () => [200, 60, 40, 1, 2, 3, 1, 2, 3, 200, 60, 40], { tRNS: [0, 1, 0, 2, 0, 3] }))).toEqual([red, clear, clear, red, red, clear, clear, red]);
});
