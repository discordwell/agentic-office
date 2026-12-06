// A face measured with a substitute that runs wider than it (fonts.ts) takes no more lines than the folder lays
// out, so text within its box fits. A substitute whose direction is not known keeps the approximate band: it may
// overflow from 85% of the box.
import type { Box, Emu } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { pieceAt } from "../pml/index.ts";
import { box, latin, NO_INSETS, oneSlide, para } from "./fit.fixture.ts";
import { layoutBody, packMetrics, SINGLE_LINE_EM } from "./index.ts";

/** One 18 pt line in `face`, in a box wide enough for it and 1.11 times its height: its fit. */
function fitAt90(face: string, italic: boolean) {
  const line = 18 * 12_700 * SINGLE_LINE_EM;
  const h = Math.round(line / 0.9);
  const w = 6 * 914_400;
  const run = para([["Line breaks here", `sz="1800" i="${italic ? 1 : 0}"`, latin(face)]]);
  const { deck, slide } = oneSlide(box({ id: 2, at: [0, 0, w, h], bodyPr: NO_INSETS, paras: run }));
  const piece = pieceAt(slide.pieces, [0]);
  if (piece?.text == null) throw new Error("no text body");
  const b: Box = { x: 0 as Emu, y: 0 as Emu, w: w as Emu, h: h as Emu };
  const l = layoutBody(piece.text, b, deck, slide, { piece: [0] }, packMetrics());
  return [l.status, l.metrics];
}

describe("a face measured with a wider substitute", () => {
  test("fits within its box, where a substitute of unknown direction may overflow", () => {
    expect([fitAt90("Segoe UI Semilight", true), fitAt90("Verdana", false)]).toEqual([
      ["fits", "approximate"],
      ["may_overflow", "approximate"],
    ]);
  });
});
