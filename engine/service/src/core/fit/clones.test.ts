// Faces a renderer may lack, measured with open faces made to their widths, break where PowerPoint does. Each column
// below lies between the width PowerPoint draws the words at, from the widths it embeds in its PDF exports (per
// 1,000 em), and the width of the class fallback.
import type { Box, Emu } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { pieceAt } from "../pml/index.ts";
import { box, latin, NO_INSETS, oneSlide, para } from "./fit.fixture.ts";
import { layoutBody, packMetrics, type BodyLayout } from "./index.ts";

const PT = 12_700;
const WORDS = "Les notes sont ici";
/** PowerPoint's own widths of WORDS' characters. */
const LIGHT: Readonly<Record<string, number>> = {
  " ": 274,
  L: 458,
  c: 444,
  e: 505,
  i: 205,
  n: 535,
  o: 561,
  s: 388,
  t: 297,
};
const SEMILIGHT: Readonly<Record<string, number>> = {
  " ": 274,
  L: 464,
  c: 453,
  e: 514,
  i: 224,
  n: 550,
  o: 573,
  s: 406,
  t: 318,
};
const GEORGIA_DIGITS = [614, 430, 559, 552, 565, 528, 566, 502, 596, 566];

const drawnPt = (text: string, widths: Readonly<Record<string, number>>, pt: number): number =>
  (text.split("").reduce((a, c) => a + (widths[c] ?? Number.NaN), 0) / 1000) * pt;

/** One run at 20 pt in a box of `widthPt` with no insets, laid out. */
function laid(text: string, face: string, widthPt: number, bold = false): BodyLayout {
  const width = Math.round(widthPt * PT);
  const run = para([[text, `sz="2000" b="${bold ? 1 : 0}"`, latin(face)]]);
  const { deck, slide } = oneSlide(
    box({ id: 2, at: [0, 0, width, 2_000_000], bodyPr: NO_INSETS, paras: run }),
  );
  const piece = pieceAt(slide.pieces, [0]);
  if (piece?.text == null) throw new Error("no text body");
  const b: Box = { x: 0 as Emu, y: 0 as Emu, w: width as Emu, h: 2_000_000 as Emu };
  return layoutBody(piece.text, b, deck, slide, { piece: [0] }, packMetrics());
}
const lines = (text: string, face: string, widthPt: number, bold = false): readonly number[] =>
  laid(text, face, widthPt, bold).lines;

describe("a face the server lacks, measured with its metric clone", () => {
  test("Segoe UI Light keeps on one line what PowerPoint draws on one", () => {
    const column = drawnPt(WORDS, LIGHT, 20) * 1.02;
    expect(lines(WORDS, "Segoe UI Light", column)).toEqual([1]);
  });

  test("Segoe UI Semilight, and its bold, which PowerPoint draws at the Semilight's widths", () => {
    const column = drawnPt(WORDS, SEMILIGHT, 20) * 1.025;
    expect([
      lines(WORDS, "Segoe UI Semilight", column),
      lines(WORDS, "Segoe UI Semilight", column, true),
    ]).toEqual([[1], [1]]);
  });

  test("Georgia's wider digits take the second line PowerPoint gives them", () => {
    const digits = "0123456789";
    const both = 2 * ((GEORGIA_DIGITS.reduce((a, w) => a + w, 0) / 1000) * 20);
    // Short of both numbers by more than a space, so PowerPoint draws them on two lines.
    expect(lines(`${digits} ${digits}`, "Georgia", both - 8)).toEqual([2]);
  });

  test("a no-break space the clone has no glyph for is as wide as its space: the fit stays measured", () => {
    const nbsp = laid("Les notes : ici", "Segoe UI Semilight", 400);
    const space = laid("Les notes : ici", "Segoe UI Semilight", 400);
    expect([nbsp.metrics, nbsp.widest]).toEqual(["measured", space.widest]);
  });
});
