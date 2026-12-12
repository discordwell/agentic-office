// A note about particular words, written on them: a /Highlight or /Underline annotation whose /QuadPoints are the
// quoted words' boxes, one a line they cross, with the note's text as its /Contents and a popup, so a viewer shows the
// words marked and the text on hover or in its list of comments. Its drawing is the mark alone, in the page's own
// space, so it lies on the words however the page is turned: a highlight multiplies its colour into what is under it,
// so the words stay as dark as they were.
import type { NoteMark } from "@agentic-office/types";
import { latin1Bytes } from "../objects/syntax.ts";
import { pdfArray, pdfDict, pdfName, pdfNum, pdfStream, type PdfValue } from "../objects/index.ts";
import { num } from "../fill/appearance.ts";

/** A highlighter's yellow, and a blue for an underline that reads apart from the page's black text. */
export const MARK_COLOUR: Readonly<Record<NoteMark, readonly number[]>> = {
  highlight: [1, 0.92, 0.23],
  underline: [0.1, 0.35, 0.85],
};
const SUBTYPE: Readonly<Record<NoteMark, string>> = {
  highlight: "Highlight",
  underline: "Underline",
};

export const markSubtype = (mark: NoteMark): PdfValue => pdfName(SUBTYPE[mark]);

type Point = readonly [number, number];

/** Each quad of `quads`, /QuadPoints' order: top left, top right, bottom left, bottom right. */
function quadsOf(quads: readonly number[]): [Point, Point, Point, Point][] {
  const out: [Point, Point, Point, Point][] = [];
  for (let i = 0; i + 7 < quads.length; i += 8) {
    const p = (k: number): Point => [quads[i + 2 * k] ?? 0, quads[i + 2 * k + 1] ?? 0];
    out.push([p(0), p(1), p(2), p(3)]);
  }
  return out;
}

/**
 * The mark's drawing for each quad: a highlight fills it; an underline strokes its foot, a fourteenth of the line's
 * height thick and at least three quarters of a point, just inside it.
 */
function drawing(mark: NoteMark, quads: readonly number[]): string {
  const colour = MARK_COLOUR[mark].map(num).join(" ");
  const parts = quadsOf(quads).map(([tl, tr, bl, br]) => {
    if (mark === "highlight")
      return `${num(tl[0])} ${num(tl[1])} m ${num(tr[0])} ${num(tr[1])} l ${num(br[0])} ${num(br[1])} l ${num(bl[0])} ${num(bl[1])} l h f`;
    const [ux, uy] = [tl[0] - bl[0], tl[1] - bl[1]];
    const h = Math.hypot(ux, uy) || 1;
    const w = Math.max(0.75, h / 14);
    const [dx, dy] = [(ux / h) * (w / 2), (uy / h) * (w / 2)];
    return `${num(w)} w ${num(bl[0] + dx)} ${num(bl[1] + dy)} m ${num(br[0] + dx)} ${num(br[1] + dy)} l S`;
  });
  const paint = mark === "highlight" ? `/Mark gs ${colour} rg` : `${colour} RG`;
  return ["q", paint, ...parts, "Q"].join("\n");
}

/** The mark's normal appearance over `box`, the annotation's /Rect, in the page's own space. */
export function markAppearance(
  mark: NoteMark,
  box: readonly number[],
  quads: readonly number[],
): PdfValue {
  const multiply = pdfDict([["Mark", pdfDict([["BM", pdfName("Multiply")]])]]);
  return pdfStream(
    [
      ["Type", pdfName("XObject")],
      ["Subtype", pdfName("Form")],
      ["BBox", pdfArray(box.map(pdfNum))],
      ...(mark === "highlight"
        ? [["Resources", pdfDict([["ExtGState", multiply]])] as [string, PdfValue]]
        : []),
    ],
    latin1Bytes(drawing(mark, quads)),
  );
}
