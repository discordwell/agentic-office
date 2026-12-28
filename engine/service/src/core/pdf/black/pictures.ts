// A picture with the pixels under some boxes painted over, as a new picture: it is drawn by itself at its own size, which
// takes any way of packing one apart, painted black where the boxes lie, and written again. What says which of its pixels
// show is a picture too, and is made to show there.
import type { PdfEngine } from "@agentic-office/contracts";
import { PDF_OPEN_LIMITS } from "@agentic-office/contracts";
import type { ObjRef } from "@agentic-office/types";
import { zlibSync } from "fflate";
import type { ImageDrawn, Matrix } from "../content/walk.ts";
import {
  arrayOf,
  dictOf,
  nameOf,
  numOf,
  pdfArray,
  pdfDict,
  pdfName,
  pdfNum,
  pdfRef,
  pdfStream,
  wholeFile,
  type ObjectDoc,
  type PdfValue,
} from "../objects/index.ts";
import { latin1Bytes } from "../objects/syntax.ts";
import { copier, numbersFrom, type Written } from "../pages/copy.ts";
import { decodePng, type Pixels } from "../projection/png.ts";
import { at, resolve } from "../read/values.ts";
import { jpegOf } from "./jpeg.ts";
import { pixelsUnder, type Area } from "./take.ts";

/** A picture of more pixels than this is not taken apart. */
const MOST = 60_000_000;
/** A page is no longer than this, in points. */
const LONGEST = 14_000;

/** What a picture's dictionary says besides its own pixels, and of other pictures. */
const BESIDE = new Set(["SMask", "Mask", "Alternates", "OPI", "Metadata", "PieceInfo", "StructParent", "OC", "Name", "AF", "Measure", "PtData", "Matte"]);

/** The picture alone as it is stored, each of its pixels one of the drawing's; null where it cannot be drawn so. */
async function pixelsOf(doc: ObjectDoc, picture: PdfValue, engine: PdfEngine): Promise<Pixels | null> {
  const value = resolve(doc, picture);
  const [w, h] = [numOf(at(doc, value, "Width")) ?? 0, numOf(at(doc, value, "Height")) ?? 0];
  if (value?.t !== "stream" || w < 1 || h < 1 || w * h > MOST) return null;
  const out = new Map<number, Written>();
  const copy = copier({ doc, own: false, pages: new Map(), cut: new Set(), instead: () => null, entries: (d) => d }, numbersFrom(6), out);
  const alone = copy.value({ t: "stream", v: { dict: new Map([...value.v.dict].filter(([k]) => !BESIDE.has(k))), raw: value.v.raw } });
  const scale = Math.min(1, LONGEST / Math.max(w, h));
  const [pw, ph] = [w * scale, h * scale];
  const placed = (num: number, v: PdfValue): Written => ({ num, gen: 0, value: v });
  const ref = (n: number): PdfValue => pdfRef(`${n} 0 R` as ObjRef);
  const bytes = wholeFile(
    latin1Bytes("%PDF-1.7"),
    [
      placed(1, pdfDict([["Type", pdfName("Catalog")], ["Pages", ref(2)]])),
      placed(2, pdfDict([["Type", pdfName("Pages")], ["Kids", pdfArray([ref(3)])], ["Count", pdfNum(1)]])),
      placed(3, pdfDict([["Type", pdfName("Page")], ["Parent", ref(2)], ["MediaBox", pdfArray([0, 0, pw, ph].map(pdfNum))], ["Contents", ref(4)], ["Resources", pdfDict([["XObject", pdfDict([["I", ref(5)]])]])]])),
      placed(4, pdfStream([], latin1Bytes(`q ${pw} 0 0 ${ph} 0 0 cm /I Do Q`))),
      placed(5, alone),
      ...out.values(),
    ],
    [["Root", ref(1)]],
  );
  const opened = await engine.open(bytes, PDF_OPEN_LIMITS.openMs);
  if ("refused" in opened) return null;
  try {
    const drawn = decodePng(await opened.render(0, { longSidePx: Math.max(w, h), clip: null, withForms: false, loose: true }));
    return drawn.width === w && drawn.height === h ? drawn : null;
  } finally {
    opened.close();
  }
}

/** The kinds of packing that photographs come in. */
const PHOTO = new Set(["DCTDecode", "DCT", "JPXDecode"]);
const isPhoto = (doc: ObjectDoc, v: PdfValue | null): boolean => {
  const filter = at(doc, v, "Filter");
  return [nameOf(filter), ...(arrayOf(filter) ?? []).map((f) => nameOf(resolve(doc, f)))].some((f) => f !== null && PHOTO.has(f));
};

const image = (w: number, h: number, more: readonly (readonly [string, PdfValue])[], data: Uint8Array, filter = "FlateDecode"): PdfValue =>
  pdfStream([["Type", pdfName("XObject")], ["Subtype", pdfName("Image")], ["Width", pdfNum(w)], ["Height", pdfNum(h)], ...more, ["Filter", pdfName(filter)]], data);

/** One bit a pixel, rows from the top, each from a byte of its own: 1 where `is` says so. */
function bitsOf(w: number, h: number, is: (k: number) => boolean): Uint8Array {
  const row = (w + 7) >> 3;
  const out = new Uint8Array(row * h);
  for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) if (is(y * w + x)) out[y * row + (x >> 3)] = (out[y * row + (x >> 3)] ?? 0) | (0x80 >> (x & 7));
  return zlibSync(out);
}

/** Rows with what each differs in from the one over it, as PNG has them, which packs a drawing's better. */
function rowsOf(data: Uint8Array, w: number, h: number, channels: 1 | 3): { readonly bytes: Uint8Array; readonly parms: PdfValue } {
  const row = w * channels;
  const out = new Uint8Array(h * (row + 1));
  for (let y = 0; y < h; y++) {
    out[y * (row + 1)] = 2;
    for (let k = 0; k < row; k++) out[y * (row + 1) + 1 + k] = ((data[y * row + k] ?? 0) - (y === 0 ? 0 : (data[(y - 1) * row + k] ?? 0))) & 0xff;
  }
  return { bytes: zlibSync(out), parms: pdfDict([["Predictor", pdfNum(15)], ["Colors", pdfNum(channels)], ["BitsPerComponent", pdfNum(8)], ["Columns", pdfNum(w)]]) };
}

/** The pixels of a picture under the areas set to `value`. */
function painted(p: Pixels, ctm: Matrix, areas: readonly Area[], value: number): Pixels {
  const rgb = p.rgb.slice();
  const is = pixelsUnder(ctm, p.width, p.height, areas);
  for (let y = 0; y < p.height; y++) for (let x = 0; x < p.width; x++) if (is(x, y)) rgb.fill(value, 3 * (y * p.width + x), 3 * (y * p.width + x) + 3);
  return { ...p, rgb };
}

const isGrey = ({ rgb }: Pixels): boolean => {
  for (let k = 0; k < rgb.length; k += 3) if (rgb[k] !== rgb[k + 1] || rgb[k] !== rgb[k + 2]) return false;
  return true;
};
const greyOf = ({ rgb }: Pixels): Uint8Array => Uint8Array.from({ length: rgb.length / 3 }, (_, k) => rgb[3 * k] ?? 0);

export type Blackened = { readonly ok: true; readonly value: PdfValue } | { readonly ok: false };

/** The picture a page draws at `i`, with nothing of it left under the areas. `add` gives an object its reference. */
export async function blackened(doc: ObjectDoc, i: ImageDrawn, areas: readonly Area[], engine: PdfEngine, add: (value: PdfValue) => PdfValue): Promise<Blackened> {
  const value = i.ref === null ? null : doc.get(i.ref);
  const dict = dictOf(value);
  if (value === null || dict === null) return { ok: false };
  const beside: [string, PdfValue][] = [];
  const soft = resolve(doc, dict.get("SMask"));
  const mask = resolve(doc, dict.get("Mask"));
  if ((numOf(resolve(doc, dict.get("SMaskInData"))) ?? 0) !== 0 || mask?.t === "array") return { ok: false };
  if (soft !== null) {
    const shows = await pixelsOf(doc, soft, engine);
    if (shows === null) return { ok: false };
    const { bytes, parms } = rowsOf(greyOf(painted(shows, i.ctm, areas, 255)), shows.width, shows.height, 1);
    beside.push(["SMask", add(image(shows.width, shows.height, [["ColorSpace", pdfName("DeviceGray")], ["BitsPerComponent", pdfNum(8)], ["DecodeParms", parms]], bytes))]);
  } else if (mask?.t === "stream") {
    // Its pixels are drawn where the picture shows.
    const shows = await pixelsOf(doc, mask, engine);
    if (shows === null) return { ok: false };
    const { rgb } = painted(shows, i.ctm, areas, 0);
    beside.push(["Mask", add(image(shows.width, shows.height, [["ImageMask", { t: "bool", v: true }], ["BitsPerComponent", pdfNum(1)]], bitsOf(shows.width, shows.height, (k) => (rgb[3 * k] ?? 0) > 127)))]);
  }
  const p = await pixelsOf(doc, value, engine);
  if (p === null) return { ok: false };
  const stencil = resolve(doc, dict.get("ImageMask"));
  const [w, h] = [p.width, p.height];
  if (stencil?.t === "bool" && stencil.v) {
    const { rgb } = painted(p, i.ctm, areas, 255);
    return { ok: true, value: image(w, h, [["ImageMask", { t: "bool", v: true }], ["BitsPerComponent", pdfNum(1)]], bitsOf(w, h, (k) => (rgb[3 * k] ?? 0) > 127)) };
  }
  const now = painted(p, i.ctm, areas, 0);
  const grey = isGrey(now);
  const space = ["ColorSpace", pdfName(grey ? "DeviceGray" : "DeviceRGB")] as const;
  if (isPhoto(doc, value)) return { ok: true, value: image(w, h, [space, ["BitsPerComponent", pdfNum(8)], ...beside], jpegOf(now.rgb, w, h, grey), "DCTDecode") };
  const data = grey ? greyOf(now) : now.rgb;
  if (grey && data.every((v) => v === 0 || v === 255)) return { ok: true, value: image(w, h, [space, ["BitsPerComponent", pdfNum(1)], ...beside], bitsOf(w, h, (k) => data[k] === 255)) };
  const { bytes, parms } = rowsOf(data, w, h, grey ? 1 : 3);
  return { ok: true, value: image(w, h, [space, ["BitsPerComponent", pdfNum(8)], ["DecodeParms", parms], ...beside], bytes) };
}

/** Whether a picture has one colour alone under the areas: so dark, or for one that paints with the page's colour, none. */
export async function isBlack(doc: ObjectDoc, i: ImageDrawn, areas: readonly Area[], engine: PdfEngine): Promise<boolean> {
  const value = i.ref === null ? null : doc.get(i.ref);
  const p = value === null ? null : await pixelsOf(doc, value, engine);
  if (p === null) return false;
  const stencil = at(doc, value, "ImageMask");
  const is = pixelsUnder(i.ctm, p.width, p.height, areas);
  for (let y = 0; y < p.height; y++)
    for (let x = 0; x < p.width; x++) {
      const k = 3 * (y * p.width + x);
      if (!is(x, y)) continue;
      const light = Math.max(p.rgb[k] ?? 0, p.rgb[k + 1] ?? 0, p.rgb[k + 2] ?? 0);
      if (stencil?.t === "bool" && stencil.v ? light < 200 : light > 60) return false;
    }
  return true;
}
