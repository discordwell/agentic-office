// One picture file as a PDF: a page a picture, each drawn once by its page. The page writer (core/pdf/pages) joins it
// with the other files' pages as it joins any PDF's.
import { zlibSync } from "fflate";
import type { HandoutPaper, ObjRef } from "@agentic-office/types";
import {
  objRef,
  pdfArray,
  pdfDict,
  pdfName,
  pdfNum,
  pdfRef,
  pdfStr,
  pdfStream,
  refParts,
  wholeFile,
  type PdfValue,
} from "../objects/index.ts";
import { matrixOf, placed, type PlacedImage } from "./place.ts";
import type { ImageSpace, PageImage } from "./types.ts";

const latin1 = (text: string): Uint8Array => Uint8Array.from(text, (c) => c.charCodeAt(0) & 0xff);
const DEVICE = { gray: "DeviceGray", rgb: "DeviceRGB", cmyk: "DeviceCMYK" } as const;
const CHANNELS = { gray: 1, rgb: 3, cmyk: 4, indexed: 1 } as const;

/** Takes an object and gives the reference that stands for it. */
export interface Adds {
  add(value: PdfValue): PdfValue;
}

/** The file's objects as they are added, each under the next number. */
class Objects {
  readonly all: { readonly num: number; readonly gen: number; readonly value: PdfValue }[] = [];
  private next = 1;
  ref(): ObjRef {
    return objRef(this.next++, 0);
  }
  put(ref: ObjRef, value: PdfValue): PdfValue {
    this.all.push({ ...refParts(ref), value });
    return pdfRef(ref);
  }
  add(value: PdfValue): PdfValue {
    return this.put(this.ref(), value);
  }
}

function spaceValue(s: ImageSpace, objects: Adds): PdfValue {
  if (s.t === "indexed") {
    const last = Math.min(255, s.rgb.length / 3 - 1);
    return pdfArray([pdfName("Indexed"), pdfName("DeviceRGB"), pdfNum(last), pdfStr(s.rgb.subarray(0, (last + 1) * 3))]);
  }
  if (s.icc === null) return pdfName(DEVICE[s.t]);
  const profile = objects.add(
    pdfStream(
      [["N", pdfNum(CHANNELS[s.t])], ["Alternate", pdfName(DEVICE[s.t])], ["Filter", pdfName("FlateDecode")]],
      zlibSync(s.icc),
    ),
  );
  return pdfArray([pdfName("ICCBased"), profile]);
}

/** A picture's own object. */
export function imageValue(p: PageImage, objects: Adds): PdfValue {
  const n = CHANNELS[p.space.t];
  const { data } = p;
  const parms =
    data.t === "png_rows"
      ? pdfDict([
          ["Predictor", pdfNum(15)],
          ["Colors", pdfNum(n)],
          ["BitsPerComponent", pdfNum(p.bits)],
          ["Columns", pdfNum(p.w)],
        ])
      : data.transform === null
        ? null
        : pdfDict([["ColorTransform", pdfNum(data.transform)]]);
  return pdfStream(
    [
      ["Type", pdfName("XObject")],
      ["Subtype", pdfName("Image")],
      ["Width", pdfNum(p.w)],
      ["Height", pdfNum(p.h)],
      ["ColorSpace", spaceValue(p.space, objects)],
      ["BitsPerComponent", pdfNum(p.bits)],
      ...(p.inverted
        ? [["Decode", pdfArray(Array.from({ length: n * 2 }, (_, i) => pdfNum(i % 2 === 0 ? 1 : 0)))] as const]
        : []),
      ["Filter", pdfName(data.t === "jpeg" ? "DCTDecode" : "FlateDecode")],
      ...(parms === null ? [] : [["DecodeParms", parms] as const]),
      ...(p.alpha === undefined ? [] : [["SMask", objects.add(maskValue(p, p.alpha))] as const]),
    ],
    data.bytes,
  );
}

/** How much of each pixel of a picture shows, as a picture of its own. */
const maskValue = (p: PageImage, alpha: Uint8Array): PdfValue =>
  pdfStream(
    [
      ["Type", pdfName("XObject")],
      ["Subtype", pdfName("Image")],
      ["Width", pdfNum(p.w)],
      ["Height", pdfNum(p.h)],
      ["ColorSpace", pdfName("DeviceGray")],
      ["BitsPerComponent", pdfNum(8)],
      ["Filter", pdfName("FlateDecode")],
    ],
    alpha,
  );

const n4 = (n: number): string => (Math.round(n * 10_000) / 10_000).toString();

export interface PicturePages {
  readonly bytes: Uint8Array;
  readonly placed: readonly PlacedImage[];
}

/** The PDF of a page a picture, each drawn into its box; `stands`: the pages' sizes and the boxes, in the pictures' order. */
function pdfOf(images: readonly PageImage[], stands: readonly Pick<PlacedImage, "size" | "box">[]): Uint8Array {
  const objects = new Objects();
  const [catalog, tree] = [objects.ref(), objects.ref()];
  const kids = stands.flatMap((at, i) => {
    const p = images[i];
    if (p === undefined) return [];
    const image = objects.add(imageValue(p, objects));
    const draw = `q ${matrixOf(p, at.box).map(n4).join(" ")} cm /Picture Do Q`;
    return objects.add(
      pdfDict([
        ["Type", pdfName("Page")],
        ["Parent", pdfRef(tree)],
        ["MediaBox", pdfArray([0, 0, ...at.size].map(pdfNum))],
        ["Resources", pdfDict([["XObject", pdfDict([["Picture", image]])]])],
        ["Contents", objects.add(pdfStream([], latin1(draw)))],
      ]),
    );
  });
  objects.put(tree, pdfDict([["Type", pdfName("Pages")], ["Kids", pdfArray(kids)], ["Count", pdfNum(kids.length)]]));
  objects.put(catalog, pdfDict([["Type", pdfName("Catalog")], ["Pages", pdfRef(tree)]]));
  return wholeFile(latin1("%PDF-1.7"), objects.all, [["Root", pdfRef(catalog)]]);
}

export function picturePages(
  images: readonly PageImage[],
  asked: HandoutPaper | null,
  beside: HandoutPaper | null,
): PicturePages {
  const stands = images.map((p) => placed(p, asked, beside));
  return { bytes: pdfOf(images, stands), placed: stands };
}

/** A page that is the picture and no more, a point a pixel, as it is stored: its orientation is left to who shows it. */
export function pictureAlone(p: PageImage): Uint8Array {
  const box = { x: 0, y: 0, w: p.w, h: p.h };
  return pdfOf([{ ...p, orientation: 1 }], [{ size: [p.w, p.h], box }]);
}
