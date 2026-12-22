// A caption drawn over the last line of a large headline, at nearly its height: the drawing's reader must not take the
// headline's ink for the caption's, so ao look says no caption runs above its box, and says the two are drawn over
// each other, as they are. A caption that does run above its box is still named. A stand-in soffice draws.
import { afterEach, describe, expect, it } from "vitest";
import { box, writePptx, type GPiece } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { contentPdf, drawingPdf } from "./testing/toc.ts";

afterEach(removeCopies);

const HEADLINE = ["Two boats now, one", "if we must"] as const;
const CAPTION = "The club keeps both boats until the slipway opens again in spring";
/** The headline's box and the caption's, in inches: the caption's top is above the headline's foot. */
const BIG = { x: 0.9, y: 2.1, w: 11.5, h: 3.4 };
const SMALL = { x: 0.9, y: 5.2, w: 11.5, h: 0.6 };

const textBox = (name: string, at: typeof BIG, text: string, size: number): GPiece => ({
  kind: "shape",
  name,
  textBox: true,
  box: box(at.x, at.y, at.w, at.h),
  body: { paras: [{ runs: [{ text, size }] }] },
});

const deck = (): Uint8Array =>
  writePptx({
    title: "Boat advice",
    theme: {
      name: "Office",
      colors: {
        dk1: "000000",
        lt1: "FFFFFF",
        dk2: "22304A",
        lt2: "E7E6E6",
        accent1: "1F4E79",
        accent2: "C55A11",
        accent3: "70AD47",
        accent4: "FFC000",
        accent5: "5B9BD5",
        accent6: "A5A5A5",
        hlink: "0563C1",
        folHlink: "954F72",
      },
      major: "Cambria",
      minor: "Calibri",
    },
    sectionTitleSize: 40,
    slides: [
      {
        layout: "Blank",
        pieces: [
          textBox("Headline", BIG, HEADLINE.join(" "), 88),
          textBox("Caption", SMALL, CAPTION, 20),
        ],
      },
    ],
    charts: [],
    media: [],
    footerStyles: true,
  });

/**
 * The slide drawn: its headline on two centred lines and then the caption, their baselines `down` inches from its top.
 * The caption's first words are left of the headline's last line, the rest under it.
 */
function drawn(captionDown: number): Uint8Array {
  const at = (text: string, size: number, down: number, x: number): string =>
    `BT /F1 ${size} Tf ${x} ${540 - down * 72} Td (${text}) Tj ET`;
  const texts = [
    at(HEADLINE[0], 88, 3.4, 100),
    at(HEADLINE[1], 88, 5.35, 330),
    at(CAPTION, 20, captionDown, 72),
  ];
  return contentPdf([texts.join("\n")], "960 540");
}

/** What ao look says of the texts' places on the drawn slide, each piece by its name. */
async function said(captionDown: number): Promise<string[]> {
  const file = written("Boat advice.pptx", deck());
  const open = await runAo(["open", file], {});
  expect(open.exit, open.text).toBe(0);
  const look = await runAo(["look", file], drawingPdf(drawn(captionDown)));
  expect(look.exit, look.text).toBe(0);
  return look.text.split("\n").filter((l) => /its box as drawn|drawn over each other/u.test(l));
}

describe("a caption drawn over a large headline's last line", () => {
  it("does not take the headline's ink for its own: no word of a box it runs above", async () => {
    // Its baseline is 0.27 in under its box's top, where 20 pt capitals are 0.2 in tall: its ink is inside its box.
    const notes = await said(5.47);
    expect(notes.filter((l) => l.includes("above its box"))).toEqual([]);
    expect(notes).toEqual([expect.stringContaining("are drawn over each other")]);
  });

  it("is still named where its own ink is above its box", async () => {
    const notes = await said(5.2);
    expect(notes).toContainEqual(expect.stringMatching(/runs 0\.5 cm \(0\.2 in\) above its box as drawn/u));
  });
});
