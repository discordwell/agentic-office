// A note about particular words, written on them: a /Highlight or /Underline annotation whose /QuadPoints are the
// quoted words' boxes, one a line they cross, with the note's text as its /Contents and a popup, so a viewer shows the
// words marked and the text on hover or in its list of comments. Its drawing is the mark alone, in the page's own
// space, so it lies on the words however the page is turned: a highlight multiplies its colour into what is under it,
// so the words stay as dark as they were. A mark takes the ink its line names, so its colour says what its note finds;
// with none, its kind's own colour (inks.ts).
import type { QuadMark } from "@agentic-office/types";
import { latin1Bytes } from "../objects/syntax.ts";
import { pdfArray, pdfDict, pdfName, pdfNum, pdfStream, type PdfValue } from "../objects/index.ts";
import { num } from "../fill/appearance.ts";

const SUBTYPE: Readonly<Record<QuadMark, string>> = {
  highlight: "Highlight",
  underline: "Underline",
  strikeout: "StrikeOut",
  squiggly: "Squiggly",
};

export const markSubtype = (mark: QuadMark): PdfValue => pdfName(SUBTYPE[mark]);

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

/** How far up a line's height a strikeout crosses it: through the middle of its small letters. */
const STRUCK = 0.42;

/**
 * The mark's drawing for each quad: a highlight fills it; an underline strokes its foot, a fourteenth of the line's
 * height thick and at least three quarters of a point, just inside it; a strikeout does so further up, and a squiggly
 * line goes up and down along the foot.
 */
function drawing(mark: QuadMark, quads: readonly number[], rgb: readonly number[]): string {
  const colour = rgb.map(num).join(" ");
  const parts = quadsOf(quads).map(([tl, tr, bl, br]) => {
    if (mark === "highlight")
      return `${num(tl[0])} ${num(tl[1])} m ${num(tr[0])} ${num(tr[1])} l ${num(br[0])} ${num(br[1])} l ${num(bl[0])} ${num(bl[1])} l h f`;
    const [ux, uy] = [tl[0] - bl[0], tl[1] - bl[1]];
    const h = Math.hypot(ux, uy) || 1;
    const w = Math.max(0.75, h / 14);
    const up = mark === "strikeout" ? h * STRUCK : w / 2;
    const [dx, dy] = [(ux / h) * up, (uy / h) * up];
    if (mark === "squiggly") {
      const [rx, ry] = [br[0] - bl[0], br[1] - bl[1]];
      const steps = Math.max(2, Math.round(Math.hypot(rx, ry) / (1.6 * w)));
      const at = (k: number): string => {
        const high = k % 2 === 0 ? 0.5 : 2;
        return `${num(bl[0] + (rx * k) / steps + (ux / h) * w * high)} ${num(bl[1] + (ry * k) / steps + (uy / h) * w * high)}`;
      };
      return `${num(w * 0.7)} w ${at(0)} m ${Array.from({ length: steps }, (_, k) => `${at(k + 1)} l`).join(" ")} S`;
    }
    return `${num(w)} w ${num(bl[0] + dx)} ${num(bl[1] + dy)} m ${num(br[0] + dx)} ${num(br[1] + dy)} l S`;
  });
  const paint = mark === "highlight" ? `/Mark gs ${colour} rg` : `${colour} RG`;
  return ["q", paint, ...parts, "Q"].join("\n");
}

/** The mark's normal appearance over `box`, the annotation's /Rect, in the page's own space, in a colour. */
export function markAppearance(
  mark: QuadMark,
  box: readonly number[],
  quads: readonly number[],
  colour: readonly number[],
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
    latin1Bytes(drawing(mark, quads, colour)),
  );
}
