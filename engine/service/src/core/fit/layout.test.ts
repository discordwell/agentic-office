// Text layout on one-slide decks. The cases use Liberation Mono, whose characters share one width, so the expected
// breaks follow from the greedy rule by counting characters.
import type { Box, Emu } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { pieceAt } from "../pml/index.ts";
import { box, latin, NO_INSETS, oneSlide, para } from "./fit.fixture.ts";
import { layoutBody, packMetrics, SINGLE_LINE_EM, type BodyLayout } from "./index.ts";

const fonts = packMetrics();
const mono = fonts.face("Liberation Mono", false, false, null);
const SIZE = 10;
/** A character as PowerPoint draws it: the face's advance rounded to its master unit, 1/576 in. */
const UNIT = 914_400 / 576;
const CHAR =
  Math.round(
    (((mono.metrics.advance(0x4d) ?? 0) / mono.metrics.unitsPerEm) * SIZE * 12_700) / UNIT,
  ) * UNIT;
const LINE = SIZE * 12_700 * SINGLE_LINE_EM;
const RUN = `sz="${SIZE * 100}"`;

/** A text box of `chars` characters' width in Liberation Mono, laid out. */
function laid(
  paras: string,
  chars: number,
  opts: { bodyPr?: string; bodyKids?: string; height?: number } = {},
): BodyLayout {
  const w = Math.round(CHAR * chars);
  const h = opts.height ?? 5_000_000;
  const { deck, slide } = oneSlide(
    box({
      id: 2,
      at: [0, 0, w, h],
      bodyPr: `${NO_INSETS} ${opts.bodyPr ?? ""}`,
      paras,
      ...(opts.bodyKids === undefined ? {} : { bodyKids: opts.bodyKids }),
    }),
  );
  const piece = pieceAt(slide.pieces, [0]);
  if (piece?.text == null) throw new Error("no text body");
  const b: Box = { x: 0 as Emu, y: 0 as Emu, w: w as Emu, h: h as Emu };
  return layoutBody(piece.text, b, deck, slide, { piece: [0] }, fonts);
}

const monoRun = (t: string): string => para([[t, RUN, latin("Liberation Mono")]]);

describe("line breaking", () => {
  test("breaks at the last space that fits", () => {
    // 20 characters of room: "aaaa bbbb cccc dddd" is 19, and "eeee" would need 24.
    const l = laid(monoRun("aaaa bbbb cccc dddd eeee ffff"), 20.5);
    expect(l.lines).toEqual([2]);
    expect(l.metrics).toBe("measured");
  });

  test("a word longer than the line breaks between characters", () => {
    expect(laid(monoRun("abcdefghijklmnopqrstuvwxyz"), 10.5).lines).toEqual([3]);
  });

  test("breaks after a hyphen", () => {
    // In 6 characters of room "aa bb-" fills the first line; with no break after the hyphen it would be "aa" alone.
    const l = laid(monoRun("aa bb-cc"), 6.5);
    expect(l.lines).toEqual([2]);
    expect(l.widest).toBe(Math.round(CHAR * 6));
  });

  test("a:br forces a line, and wrap none breaks nowhere else", () => {
    const paras = `<a:p><a:r><a:rPr lang="en-US" ${RUN}>${latin("Liberation Mono")}</a:rPr><a:t>one two three four</a:t></a:r><a:br><a:rPr lang="en-US" ${RUN}/></a:br><a:r><a:rPr lang="en-US" ${RUN}>${latin("Liberation Mono")}</a:rPr><a:t>five</a:t></a:r></a:p>`;
    // "one two" | "three" | "four" then the break | "five".
    expect(laid(paras, 9.5).lines).toEqual([4]);
    const unwrapped = laid(paras, 9.5, { bodyPr: 'wrap="none"' });
    expect(unwrapped.lines).toEqual([2]);
    expect(unwrapped.widest).toBe(Math.round(CHAR * 18));
  });

  test("a narrower box never holds the text in fewer lines", () => {
    const text = "the quick brown fox jumps over the lazy dog and runs far away";
    let last = 0;
    for (let chars = 40; chars >= 6; chars -= 2) {
      const [n = 0] = laid(monoRun(text), chars + 0.5).lines;
      expect(n).toBeGreaterThanOrEqual(last);
      last = n;
    }
  });
});

describe("height and status", () => {
  test("needs is the lines' single-spacing height plus the insets", () => {
    const l = laid(`${monoRun("aaaa bbbb cccc dddd eeee ffff")}${monoRun("x")}`, 20.5);
    expect(l.lines).toEqual([2, 1]);
    expect(Math.abs(l.needs - 3 * LINE)).toBeLessThanOrEqual(1);
  });

  test("a percentage of space before a paragraph is that share of its size", () => {
    const spaced = `<a:p><a:pPr><a:spcBef><a:spcPct val="50000"/></a:spcBef></a:pPr><a:r><a:rPr lang="en-US" ${RUN}>${latin("Liberation Mono")}</a:rPr><a:t>two</a:t></a:r></a:p>`;
    const l = laid(`${monoRun("one")}${spaced}`, 20.5);
    expect(Math.abs(l.needs - (2 * LINE + 0.5 * SIZE * 12_700))).toBeLessThanOrEqual(1);
  });

  test("a measured fit fits within the room less 2%, overflows past 2% over, and may overflow between", () => {
    const text = monoRun("aaaa bbbb cccc dddd eeee ffff");
    expect(laid(text, 20.5, { height: Math.round(2 * LINE * 1.03) }).status).toBe("fits");
    expect(laid(text, 20.5, { height: Math.round(2 * LINE) }).status).toBe("may_overflow");
    expect(laid(text, 20.5, { height: Math.round(2 * LINE * 0.9) }).status).toBe("overflows");
  });

  test("an approximate fit never says overflows", () => {
    const text = para([
      ["a long line of text in a face pack 1 does not hold", RUN, latin("Verdana")],
    ]);
    const l = laid(text, 12.5, { height: Math.round(LINE) });
    expect(l.metrics).toBe("approximate");
    expect(l.status).toBe("may_overflow");
    expect(l.faces).toContainEqual(
      expect.objectContaining({ name: "Verdana", status: "substitute" }),
    );
  });

  test("vertical and WordArt text are not computed, with the reason", () => {
    expect(laid(monoRun("up"), 10, { bodyPr: 'vert="vert270"' })).toMatchObject({
      status: "not_computed",
      why: "vertical text",
    });
    const warp = (prst: string): string => `<a:prstTxWarp prst="${prst}"><a:avLst/></a:prstTxWarp>`;
    expect(laid(monoRun("arch"), 10, { bodyKids: warp("textArchUp") })).toMatchObject({
      status: "not_computed",
      why: "WordArt",
    });
    expect(laid(monoRun("plain"), 10, { bodyKids: warp("textNoShape") }).status).toBe("fits");
  });

  test("the lines' area follows the vertical anchor", () => {
    const text = monoRun("one line");
    const h = 2_000_000;
    const top = laid(text, 20, { height: h });
    const bottom = laid(text, 20, { height: h, bodyPr: 'anchor="b"' });
    const centre = laid(text, 20, { height: h, bodyPr: 'anchor="ctr"' });
    expect(top.covered?.y).toBe(0);
    expect(Math.abs((bottom.covered?.y ?? 0) + (bottom.covered?.h ?? 0) - h)).toBeLessThanOrEqual(
      1,
    );
    expect(
      Math.abs((centre.covered?.y ?? 0) * 2 + (centre.covered?.h ?? 0) - h),
    ).toBeLessThanOrEqual(2);
  });
});

const bulleted = (pPr: string, t: string): string =>
  `<a:p><a:pPr ${pPr}><a:buFont typeface="Liberation Mono"/><a:buChar char="•"/></a:pPr><a:r><a:rPr lang="en-US" ${RUN}>${latin("Liberation Mono")}</a:rPr><a:t>${t}</a:t></a:r></a:p>`;

describe("where a paragraph draws", () => {
  test("a bullet is drawn at the lesser of marL and marL + indent, its words past it, and its line from it", () => {
    const four = Math.round(4 * CHAR);
    const hanging = laid(bulleted(`marL="${four}" indent="-${four}"`, "one"), 20.5);
    const indented = laid(bulleted(`marL="0" indent="${Math.round(CHAR / 2)}"`, "two"), 20.5);
    expect({
      lefts: [hanging, indented].map((l) => [l.words[0]?.x, l.covered?.x]),
      // The indent is narrower than the bullet, so the words start at its end: a bullet and three characters.
      indented: Math.round((indented.words[0]?.w ?? 0) / CHAR),
    }).toEqual({
      lefts: [
        [0, 0],
        [0, 0],
      ],
      indented: 4,
    });
  });

  test("the first paragraph's space before takes no room at the top of the box", () => {
    const spaced = `<a:p><a:pPr><a:spcBef><a:spcPts val="2000"/></a:spcBef></a:pPr><a:r><a:rPr lang="en-US" ${RUN}>${latin("Liberation Mono")}</a:rPr><a:t>one</a:t></a:r></a:p>`;
    const l = laid(`${spaced}${spaced}`, 20.5);
    // The second paragraph's 20 pt still counts.
    expect({ top: l.words[0]?.y, needs: l.needs }).toEqual({
      top: 0,
      needs: 2 * LINE + 20 * 12_700,
    });
  });

  test("a shrink-to-fit body needs no room for the empty lines after its last words", () => {
    const empty = `<a:p><a:endParaRPr lang="en-US" ${RUN}/></a:p>`;
    const broken = `<a:p><a:r><a:rPr lang="en-US" ${RUN}>${latin("Liberation Mono")}</a:rPr><a:t>words</a:t></a:r><a:br><a:rPr lang="en-US" ${RUN}/></a:br></a:p>`;
    const shrink = { bodyKids: "<a:normAutofit/>", height: Math.round(1.5 * LINE) };
    const trailing = `${monoRun("words")}${empty}${empty}${empty}`;
    const bodies = [laid(trailing, 20.5, shrink), laid(broken, 20.5, shrink)];
    expect(bodies.map((l) => [l.status, l.needs])).toEqual([
      ["fits", LINE],
      ["fits", LINE],
    ]);
  });
});
