// An EngineDoc that answers characters and page objects the test lays out, for the reader's tests: what PDFium would
// give for text set in lines, without loading PDFium. Display space: points, top left origin.
import type { EngineDoc } from "@agentic-office/contracts";
import type { Rect } from "@agentic-office/types";
import { encodePng } from "../../projection/png.ts";
import type { EngineChar } from "../lines.ts";

/** The drawing of any page: white, a pixel. */
const BLANK = encodePng({ width: 1, height: 1, rgb: new Uint8Array(3).fill(255) });

type PageObject = Awaited<ReturnType<EngineDoc["objects"]>>[number];

export interface TextRun {
  readonly text: string;
  readonly x: number;
  readonly baseline: number;
  readonly size?: number;
  readonly font?: string;
  readonly mode?: number;
  readonly color?: string;
  readonly obj?: number;
}

/** A run's characters: each glyph half an em wide, from 0.7 em above the baseline to the baseline. */
export function runChars(r: TextRun, first = 0): EngineChar[] {
  const size = r.size ?? 10;
  return Array.from(r.text, (ch, i) => {
    const x0 = r.x + i * size * 0.5;
    return {
      ch,
      rect:
        ch === " "
          ? { x0, top: r.baseline, x1: x0, bottom: r.baseline }
          : { x0, top: r.baseline - 0.7 * size, x1: x0 + size * 0.45, bottom: r.baseline },
      font: r.font ?? "Helvetica",
      size,
      mode: r.mode ?? 0,
      obj: r.obj ?? first,
      color: r.color ?? "#000000",
      alpha: 255,
      weight: /Bold/u.test(r.font ?? "") ? 700 : 400,
      angle: 0,
      origin: { x: x0, y: r.baseline },
      mcid: -1,
      artifact: false,
    };
  });
}

export function pathObject(
  index: number,
  rect: Rect,
  fill: string | null,
  stroke: string | null = null,
): PageObject {
  return { index, kind: "path", rect, fill, stroke, opaque: true, px: null };
}
export function imageObject(index: number, rect: Rect): PageObject {
  return {
    index,
    kind: "image",
    rect,
    fill: null,
    stroke: null,
    opaque: true,
    px: { w: 850, h: 1100 },
  };
}

export interface FakePage {
  readonly runs?: readonly TextRun[];
  readonly objects?: readonly PageObject[];
}

type FormFields = Awaited<ReturnType<EngineDoc["formFields"]>>;

/**
 * One open document whose pages answer the runs and objects given, and whose form layer lists `fields`, as PDFium
 * reads them; a fill's readers check needs each field it writes there.
 */
export function fakeEngineDoc(pages: readonly FakePage[], fields: FormFields = []): EngineDoc {
  return {
    pageCount: pages.length,
    chars: (page) =>
      Promise.resolve((pages[page]?.runs ?? []).flatMap((r, k) => runChars(r, r.obj ?? k))),
    objects: (page) => Promise.resolve(pages[page]?.objects ?? []),
    formFields: () => Promise.resolve(fields),
    annots: () => Promise.resolve([]),
    render: () => Promise.resolve(BLANK),
    close: () => undefined,
  };
}
