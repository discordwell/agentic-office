// A shape's text is laid out in the text area its preset gives it (ECMA-376 presetShapeDefinitions.xml): a rounded
// rectangle's sides come in by 0.29289 of its corner's radius, min(w, h) × adj / 100000 with adj 16667 unless written;
// an ellipse's by 0.29289 of its half width and half height. Liberation Mono at 10 pt draws 6 pt a character.
import type { Box, Emu } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { pieceAt } from "../pml/index.ts";
import { box, latin, NO_INSETS, oneSlide, para } from "./fit.fixture.ts";
import { layoutBody, packMetrics, type BodyLayout } from "./index.ts";

const fonts = packMetrics();
const [W, H] = [1_828_800, 914_400];
const CHAR = 76_200;
const IN = 0.29289;

function laid(geom: string, text: string): BodyLayout {
  const run = para([[text, 'sz="1000"', latin("Liberation Mono")]]);
  const { deck, slide } = oneSlide(
    box({ id: 2, at: [0, 0, W, H], bodyPr: NO_INSETS, paras: run, shape: true, geom }),
  );
  const piece = pieceAt(slide.pieces, [0]);
  if (piece?.text == null) throw new Error("no text body");
  const b: Box = { x: 0 as Emu, y: 0 as Emu, w: W as Emu, h: H as Emu };
  return layoutBody(piece.text, b, deck, slide, { piece: [0] }, fonts);
}

const prst = (name: string, adj?: number): string =>
  `<a:prstGeom prst="${name}"><a:avLst>${adj === undefined ? "" : `<a:gd name="adj" fmla="val ${adj}"/>`}</a:avLst></a:prstGeom>`;

describe("a shape's text area", () => {
  test("a rounded rectangle lays its text inside its corners", () => {
    const inset = ((H * 16_667) / 100_000) * IN;
    // 23 characters: the whole box holds 24, the area inside the corners less than 23.
    expect((W - 2 * inset) / CHAR).toBeLessThan(23);
    const words = "aaaaa bbbbb ccccc ddddd";
    expect(laid(prst("rect"), words).lines).toEqual([1]);
    const round = laid(prst("roundRect"), words);
    expect(round.lines).toEqual([2]);
    expect(Math.abs((round.covered?.y ?? 0) - inset)).toBeLessThanOrEqual(1);
  });

  test("a rounded rectangle's written corner sets its area", () => {
    const pill = ((H * 50_000) / 100_000) * IN;
    // 21 characters fit inside the default corners, not inside a pill's.
    expect((W - 2 * pill) / CHAR).toBeLessThan(21);
    const words = "aaaaa bbbbb ccccc ddd";
    expect(laid(prst("roundRect"), words).lines).toEqual([1]);
    expect(laid(prst("roundRect", 50_000), words).lines).toEqual([2]);
  });

  test("an ellipse lays its text inside its curve", () => {
    expect((W - W * IN) / CHAR).toBeLessThan(17);
    const words = "aaaaa bbbbb ccccc";
    expect(laid(prst("rect"), words).lines).toEqual([1]);
    expect(laid(prst("ellipse"), words).lines).toEqual([2]);
  });
});
