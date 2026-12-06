// Breaks where PowerPoint breaks: it draws each character at its advance rounded to its master unit, 1/576 in, then
// adds the run's spacing, and it breaks a line whose characters pass its column floored to a master unit (read from
// its PDF exports). Liberation Mono's characters share one width, so a line's width is a count of them.
import type { Box, Emu } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { pieceAt } from "../pml/index.ts";
import { box, latin, NO_INSETS, oneSlide, para } from "./fit.fixture.ts";
import { layoutBody, packMetrics } from "./index.ts";

const fonts = packMetrics();
const mono = fonts.face("Liberation Mono", false, false, null).metrics;
const UNIT = 914_400 / 576;
/** The face's own advance at a size, in EMU, and the one PowerPoint draws. */
const own = (pt: number): number => ((mono.advance(0x61) ?? 0) / mono.unitsPerEm) * pt * 12_700;
const drawn = (pt: number): number => Math.round(own(pt) / UNIT) * UNIT;

/** Ten characters, "aaaa bbbbb", at a size and spacing in a column of `width` EMU: its lines. */
function lines(pt: number, width: number, spc = 0): readonly number[] {
  const run = para([["aaaa bbbbb", `sz="${pt * 100}" spc="${spc}"`, latin("Liberation Mono")]]);
  const { deck, slide } = oneSlide(
    box({ id: 2, at: [0, 0, width, 2_000_000], bodyPr: NO_INSETS, paras: run }),
  );
  const piece = pieceAt(slide.pieces, [0]);
  if (piece?.text == null) throw new Error("no text body");
  const b: Box = { x: 0 as Emu, y: 0 as Emu, w: width as Emu, h: 2_000_000 as Emu };
  return layoutBody(piece.text, b, deck, slide, { piece: [0] }, fonts).lines;
}

describe("PowerPoint's master unit", () => {
  test("a character's advance is rounded to a master unit, up or down", () => {
    // At 11 pt the advance rounds up: ten fit the face's own widths but not PowerPoint's.
    expect(drawn(11)).toBeGreaterThan(own(11));
    expect(lines(11, Math.round(5 * own(11) + 5 * drawn(11)))).toEqual([2]);
    // At 9 pt it rounds down: ten fit PowerPoint's widths though not the face's own.
    expect(drawn(9)).toBeLessThan(own(9));
    expect(lines(9, Math.round(5 * own(9) + 5 * drawn(9)))).toEqual([1]);
  });

  test("a line breaks past its column floored to a master unit", () => {
    // spc -37: each character 0.37 pt narrower than its rounded advance, so ten end between two master units.
    const ten = 10 * (drawn(11) - 37 * 127);
    const column = (Math.floor(ten / UNIT) + 0.5) * UNIT;
    expect(column).toBeGreaterThan(ten);
    expect(lines(11, Math.round(column), -37)).toEqual([2]);
    expect(lines(11, Math.round((Math.floor(ten / UNIT) + 1) * UNIT), -37)).toEqual([1]);
  });
});
