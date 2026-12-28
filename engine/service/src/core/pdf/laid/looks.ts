// How a laid mark is drawn, each in a form of its own size, its corner at 0, 0: words, a tick or a cross, a stamp's words
// in a frame, a picture.
import type { Rgb } from "@agentic-office/types";
import { num, stringOf } from "../fill/appearance.ts";
import { textWidth, type DrawFont } from "../fill/fonts.ts";
import { pdfArray, pdfDict, pdfName, pdfNum, pdfStream, type PdfValue } from "../objects/index.ts";
import { latin1Bytes } from "../objects/syntax.ts";
import { matrixOf, upright } from "../pictures/place.ts";
import type { PageImage } from "../pictures/types.ts";

export interface Look {
  readonly w: number;
  readonly h: number;
  readonly drawing: string;
  /** What the drawing names: a font, a picture. */
  readonly resources: PdfValue;
}

/** The look as a form, turned with its page by `keys`. */
export const formOf = (look: Look, keys: readonly (readonly [string, PdfValue])[]): PdfValue =>
  pdfStream(
    [
      ["Type", pdfName("XObject")],
      ["Subtype", pdfName("Form")],
      ["BBox", pdfArray([0, 0, look.w, look.h].map(pdfNum))],
      ...keys,
      ["Resources", look.resources],
    ],
    latin1Bytes(look.drawing),
  );

const fill = (c: Rgb): string => `${c.map(num).join(" ")} rg`;
const stroke = (c: Rgb): string => `${c.map(num).join(" ")} RG`;
const fontOf = (font: DrawFont): PdfValue => pdfDict([["Font", pdfDict([[font.name, font.entry]])]]);

/** A line's height, of its size, and how far under its top its letters stand. */
export const LEADING = 1.2;
export const BASE = 0.9;
/** From a line's baseline up to the middle of its letters, of its size. */
export const MIDDLE = 0.35;
/** Clear on each side of words, so that a letter that leans over its place is not cut. */
export const EDGE = 2;

/** How wide a line is drawn. */
export const widthOf = (font: DrawFont, text: string, size: number): number => textWidth(font, font.encode(text).codes, size);

/** The text in lines no wider than `room`: broken between words, and inside one that is wider by itself. */
export function wrapped(font: DrawFont, text: string, size: number, room: number): string[] {
  const out: string[] = [];
  for (const given of text.split(/\r\n?|\n/u)) {
    let line = "";
    for (const word of given.split(/(?<=\s)(?=\S)/u)) {
      if (line !== "" && widthOf(font, `${line}${word}`.trimEnd(), size) > room) {
        out.push(line.trimEnd());
        line = "";
      }
      line += word;
      while (widthOf(font, line.trimEnd(), size) > room && line.trimEnd().length > 1) {
        let n = line.length - 1;
        while (n > 1 && widthOf(font, line.slice(0, n), size) > room) n--;
        out.push(line.slice(0, n));
        line = line.slice(n);
      }
    }
    out.push(line.trimEnd());
  }
  return out;
}

/** Lines of words as wide as they need, or `width` wide; `set`: at its left, 0, in its middle, 1, or at its right, 2. */
export function wordsLook(font: DrawFont, lines: readonly string[], size: number, colour: Rgb, width: number | null = null, set = 0): Look {
  const w = width ?? Math.max(size / 2, ...lines.map((l) => widthOf(font, l, size))) + 2 * EDGE;
  const h = lines.length * LEADING * size + 2 * EDGE;
  const xs = lines.map((l) => EDGE + ((w - 2 * EDGE - widthOf(font, l, size)) * set) / 2);
  const shows = lines.map((l, k) => `${k === 0 ? "" : `${num((xs[k] ?? 0) - (xs[k - 1] ?? 0))} ${num(-LEADING * size)} Td `}${stringOf(font, font.encode(l).codes)} Tj`);
  const drawing = `q ${fill(colour)} BT /${font.name} ${num(size)} Tf ${num(xs[0] ?? EDGE)} ${num(h - EDGE - BASE * size)} Td ${shows.join(" ")} ET Q`;
  return { w, h, drawing, resources: fontOf(font) };
}

const SIGNS = {
  tick: [[[0.12, 0.5], [0.4, 0.18], [0.9, 0.86]]],
  cross: [[[0.14, 0.14], [0.86, 0.86]], [[0.14, 0.86], [0.86, 0.14]]],
} as const;
export function tickLook(sign: keyof typeof SIGNS, size: number, colour: Rgb): Look {
  const lines = SIGNS[sign].map((points) => points.map(([x, y], k) => `${num(x * size)} ${num(y * size)} ${k === 0 ? "m" : "l"}`).join(" "));
  return { w: size, h: size, drawing: `q ${stroke(colour)} ${num(size * 0.12)} w 1 J 1 j ${lines.join(" S ")} S Q`, resources: pdfDict([]) };
}

/** How round a stamp's frame is, of the circle's quarter a curve draws. */
const ARC = 0.5523;
/** A stamp's words are this large in a frame so high, with so much beside them. */
const [WORDS, HIGH, BESIDE] = [18, 32, 24];
/** Words in a frame: as wide as `box` says and as high as that makes it, or in a frame of both. */
export function stampLook(font: DrawFont, said: string, box: { readonly w: number; readonly h?: number } | null, colour: Rgb): Look {
  const text = said.replace(/\s*[\r\n]+\s*/gu, " ").trim();
  const own = widthOf(font, text, WORDS) + BESIDE;
  const s = Math.min((box?.w ?? own) / own, box?.h === undefined ? Infinity : box.h / HIGH);
  const [size, w, h, pen, r] = [WORDS * s, box?.w ?? own, box?.h ?? HIGH * s, 2 * s, 5 * s];
  const [a, b, c, d] = [pen / 2, pen / 2, w - pen / 2, h - pen / 2];
  const k = r * (1 - ARC);
  const frame = [
    `${num(a + r)} ${num(b)} m ${num(c - r)} ${num(b)} l ${num(c - k)} ${num(b)} ${num(c)} ${num(b + k)} ${num(c)} ${num(b + r)} c`,
    `${num(c)} ${num(d - r)} l ${num(c)} ${num(d - k)} ${num(c - k)} ${num(d)} ${num(c - r)} ${num(d)} c`,
    `${num(a + r)} ${num(d)} l ${num(a + k)} ${num(d)} ${num(a)} ${num(d - k)} ${num(a)} ${num(d - r)} c`,
    `${num(a)} ${num(b + r)} l ${num(a)} ${num(b + k)} ${num(a + k)} ${num(b)} ${num(a + r)} ${num(b)} c h S`,
  ].join(" ");
  const words = `BT /${font.name} ${num(size)} Tf ${num((w - widthOf(font, text, size)) / 2)} ${num(h / 2 - MIDDLE * size)} Td ${stringOf(font, font.encode(text).codes)} Tj ET`;
  return { w, h, drawing: `q ${stroke(colour)} ${fill(colour)} ${num(pen)} w ${frame} ${words} Q`, resources: fontOf(font) };
}

/** `image`: the picture's object in the file. */
export function pictureLook(p: PageImage, image: PdfValue, width: number): Look {
  const [across, down] = upright(p);
  const h = (width * down) / across;
  const m = matrixOf(p, { x: 0, y: 0, w: width, h });
  return { w: width, h, drawing: `q ${m.map(num).join(" ")} cm /Picture Do Q`, resources: pdfDict([["XObject", pdfDict([["Picture", image]])]]) };
}
