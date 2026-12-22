// Where a theme's heading and body fonts are one face, text boxes drawn in it are the body font, as the master's
// text styles set them: the text class and a box's departure from it name the body font, never the heading font.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { box, writePptx, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { openedAsMade, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const words = (text: string, x: number, font?: string): GPiece => ({
  kind: "shape",
  name: "TextBox 2",
  textBox: true,
  box: box(x, 2.0, 5.0, 1.0),
  body: { paras: [{ runs: [{ text, ...(font === undefined ? {} : { font }) }] }] },
});

/** Three slides of two text boxes each in a theme whose heading and body fonts are both Calibri. */
const tolls = (): Uint8Array => {
  const slides: GSlide[] = [2, 3, 4].map((n) => ({
    layout: "Title Only",
    pieces: [
      {
        kind: "shape",
        name: "Title 1",
        ph: { type: "title", idx: 0 },
        body: { paras: [{ runs: [{ text: `Toll board ${n}` }] }] },
      },
      words("Ticket kiosk opens at 7", 1.0, n === 2 ? "Arial" : undefined),
      words("Late boats leave at 21", 7.0),
    ],
  }));
  return writePptx({
    title: "Toll board",
    theme: {
      name: "Office",
      colors: {
        dk1: "000000",
        lt1: "FFFFFF",
        dk2: "44546A",
        lt2: "E7E6E6",
        accent1: "4472C4",
        accent2: "ED7D31",
        accent3: "A5A5A5",
        accent4: "FFC000",
        accent5: "5B9BD5",
        accent6: "70AD47",
        hlink: "0563C1",
        folHlink: "954F72",
      },
      major: "Calibri",
      minor: "Calibri",
    },
    sectionTitleSize: 40,
    slides,
    charts: [],
    media: [],
  });
};

it("names the body font for text boxes where heading and body share a face", async () => {
  const file = written("Toll board.pptx", tolls());
  expect((await openedAsMade(file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const slide = readFileSync(slidePath(file, 1), "utf8");
  expect({
    klass: /^- text: body font\b/mu.test(theme),
    flag: /⚑ in Arial where the deck's other text boxes are in the body font$/mu.test(slide),
    heading: [theme, slide].some((t) => /in the heading font|^- text: heading font/mu.test(t)),
  }).toEqual({ klass: true, flag: true, heading: false });
});
