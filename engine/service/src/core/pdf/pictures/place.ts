// Where a picture stands on its page: upright as its orientation says, the page turned to its shape. A scan of a page
// fills the paper it was; any other picture stands whole and centred inside a margin. Pure: nothing is read or written.
import type { HandoutPaper } from "@agentic-office/types";
import { PAPER, type Box } from "../handout/layout.ts";
import type { PageImage } from "./types.ts";

/** 1 cm, which any printer keeps clear. */
const MARGIN = 28.35;
/**
 * A scan's height over its width, by the paper: 1.294 for Letter, 1.414 for A4, and a little to either side for a
 * trimmed edge or a scanner's whole glass (Letter's width by A4's height, 1.376). A camera's 1.328 to 1.333 and 1.5
 * stand clear of both.
 */
const SCANS: readonly { readonly paper: HandoutPaper; readonly from: number; readonly to: number }[] = [
  { paper: "Letter", from: 1.268, to: 1.32 },
  { paper: "A4", from: 1.372, to: 1.45 },
];
/** This near, the picture is the paper's shape but for whole pixels, and is set to its very edges. */
const SAME = 0.005;

export interface PlacedImage {
  readonly paper: HandoutPaper;
  readonly landscape: boolean;
  /** The page in points. */
  readonly size: readonly [number, number];
  readonly box: Box;
  /** A scan of a page, set to the paper's edges. */
  readonly fills: boolean;
  /** Pixels to the printed inch across, the picture upright. */
  readonly perInch: number;
}

const turned = (p: PageImage): boolean => p.orientation >= 5;

/** The picture's size upright, in its own pixels across. */
export function upright(p: PageImage): readonly [number, number] {
  const [w, h] = [p.w, p.h * p.tall];
  return turned(p) ? [h, w] : [w, h];
}

/** The paper a picture is a scan of, by its shape; null for any other. */
export function scanOf(p: PageImage): HandoutPaper | null {
  const [w, h] = upright(p);
  const shape = Math.max(w, h) / Math.min(w, h);
  return SCANS.find((s) => shape >= s.from && shape <= s.to)?.paper ?? null;
}

/** `asked`: the paper written after the name; `beside`: that of the pages it joins. */
export function placed(p: PageImage, asked: HandoutPaper | null, beside: HandoutPaper | null): PlacedImage {
  const scan = scanOf(p);
  const paper = asked ?? scan ?? beside ?? "Letter";
  const [w, h] = upright(p);
  const landscape = w > h;
  const [short, long] = PAPER[paper];
  const size: readonly [number, number] = landscape ? [long, short] : [short, long];
  const margin = scan === null ? MARGIN : 0;
  const [roomW, roomH] = [size[0] - 2 * margin, size[1] - 2 * margin];
  const scale = Math.min(roomW / w, roomH / h);
  const near = scan !== null && Math.abs((w * roomH) / (h * roomW) - 1) <= SAME;
  const [bw, bh] = near ? [roomW, roomH] : [w * scale, h * scale];
  const box = { x: (size[0] - bw) / 2, y: (size[1] - bh) / 2, w: bw, h: bh };
  return { paper, landscape, size, box, fills: scan !== null, perInch: (w / bw) * 72 };
}

/** The six numbers that draw the unit square an image is, its first row at the top, into `b` as it stands upright. */
export function matrixOf(p: PageImage, b: Box): readonly number[] {
  const [left, right, foot, top] = [b.x, b.x + b.w, b.y, b.y + b.h];
  switch (p.orientation) {
    case 1:
      return [b.w, 0, 0, b.h, left, foot];
    case 2:
      return [-b.w, 0, 0, b.h, right, foot];
    case 3:
      return [-b.w, 0, 0, -b.h, right, top];
    case 4:
      return [b.w, 0, 0, -b.h, left, top];
    case 5:
      return [0, -b.h, -b.w, 0, right, top];
    case 6:
      return [0, -b.h, b.w, 0, left, top];
    case 7:
      return [0, b.h, b.w, 0, left, foot];
    case 8:
      return [0, b.h, -b.w, 0, right, foot];
  }
}
