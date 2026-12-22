// A shape's text is laid out in the text area its preset gives it (ECMA-376 presetShapeDefinitions.xml): a rounded
// rectangle's sides come in by 0.29289 of its corner's radius, min(w, h) × adj / 100000 with adj 16667 unless written;
// an ellipse's by 0.29289 of its half width and half height; a diamond's is its middle half each way; a pentagon arrow's
// ends half way along its point. A freeform's is its own a:rect. Liberation Mono at 10 pt draws 6 pt a character.
import type { Box, Emu } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { pieceAt } from "../pml/index.ts";
import { box, latin, NO_INSETS, oneSlide, para } from "./fit.fixture.ts";
import { layoutBody, packMetrics, type BodyLayout } from "./index.ts";

const fonts = packMetrics();
const [W, H] = [1_828_800, 914_400];
const CHAR = 76_200;
const IN = 0.29289;

function laid(geom: string, text: string, centred = false): BodyLayout {
  const run = para([[text, 'sz="1000"', latin("Liberation Mono")]], centred ? 'algn="ctr"' : "");
  const bodyPr = `${NO_INSETS}${centred ? ' anchor="ctr"' : ""}`;
  const { deck, slide } = oneSlide(
    box({ id: 2, at: [0, 0, W, H], bodyPr, paras: run, shape: true, geom }),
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

  test("a diamond lays its text in its middle half, and a flow chart's decision as it", () => {
    // 12 characters fit half the width.
    const words = "aaaaa bbbbb ccccc";
    expect(laid(prst("diamond"), words).lines).toEqual([2]);
    expect(laid(prst("flowChartDecision"), words).lines).toEqual([2]);
    expect(laid(prst("diamond"), "aaaaa").covered?.y).toBe(H / 4);
  });

  test("a pentagon arrow lays its text up to the middle of its point, which its adjust sets", () => {
    // 24 characters fit the box, 21 the area with the point half as long as the arrow is high, 23 with a tenth.
    const words = "aaaaa bbbbb ccccc ddddd";
    expect(laid(prst("homePlate"), words).lines).toEqual([2]);
    expect(laid(prst("homePlate", 10_000), words).lines).toEqual([1]);
  });

  test("words past a diamond's middle half fit as long as its sides hold them", () => {
    // The box is 7.2 lines high: four lines of five letters run past the half between, inside the sides, six past them.
    const four = laid(prst("diamond"), "aaaaa bbbbbbb ccccccc ddddd", true);
    expect([four.lines, four.needs < four.has, four.status]).toEqual([[4], true, "fits"]);
    expect(laid(prst("diamond"), "aaaaaaa bbbbbbb ccccccc ddddddd eeeeeee fffffff", true).status).toBe("overflows");
  });

  test("a freeform lays its text in its own text area, and in its whole box where it has none", () => {
    const own = (rect: string): string =>
      `<a:custGeom><a:avLst/><a:gdLst><a:gd name="half" fmla="*/ w 1 2"/></a:gdLst><a:ahLst/><a:cxnLst/>${rect}<a:pathLst><a:path><a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="9" y="0"/></a:lnTo><a:lnTo><a:pt x="9" y="9"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom>`;
    const words = "aaaaa bbbbb ccccc";
    expect(laid(own(""), words).lines).toEqual([1]);
    expect(laid(own('<a:rect l="0" t="0" r="r" b="b"/>'), words).lines).toEqual([1]);
    expect(laid(own('<a:rect l="half" t="0" r="r" b="b"/>'), words).lines).toEqual([2]);
  });
});
