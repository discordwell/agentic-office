// Words whose colour is written as a hex equal to one of the theme's colours draw in that theme colour: a deck opened
// as it stands names no "not a theme colour" ⚑ for them, and words on their own card's fill no departure from their
// class's colour, as they are set for that fill. A hex that is no theme colour is still named.
import { readFileSync } from "node:fs";
import { box, writePptx, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { openedAsMade, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const title = (text: string): GPiece => ({
  kind: "shape",
  name: "Title 1",
  ph: { type: "title", idx: 0 },
  body: { paras: [{ runs: [{ text }] }] },
});

/** Three slides of a 28 pt text box in the theme's text colour, then a filled tile whose words are `rgb`. */
const survey = (rgb: string): Uint8Array => {
  const counts: GSlide[] = [2, 3, 4].map((n) => ({
    layout: "Title Only",
    pieces: [
      title(`Sheet ${n} of the strandline count`),
      {
        kind: "shape",
        name: "TextBox 2",
        textBox: true,
        box: box(0.9, 2.6, 11.5, 1.0),
        body: { paras: [{ runs: [{ text: `Groyne count ${n}1 at the far bank`, size: 28 }] }] },
      },
    ],
  }));
  return writePptx({
    title: "Strandline",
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
      major: "Calibri Light",
      minor: "Calibri",
    },
    sectionTitleSize: 40,
    slides: [
      ...counts,
      {
        layout: "Title Only",
        pieces: [
          title("Driftwood tally"),
          {
            kind: "shape",
            name: "Rounded Rectangle 2",
            geom: "roundRect",
            fill: { slot: "accent1" },
            box: box(7.4, 2.4, 4.4, 2.6),
            body: {
              paras: [{ runs: [{ text: "4.7 crates per barrow", size: 28, bold: true, color: { rgb } }] }],
            },
          },
        ],
      },
    ],
    charts: [],
    media: [],
  });
};

it("names no off-theme ⚑ at open for words whose hex is the theme's own white", async () => {
  const file = written("Strandline.pptx", survey("FFFFFF"));
  expect((await openedAsMade(file)).exit).toBe(0);
  const opened = readFileSync(slidePath(file, 4), "utf8");
  expect(opened).not.toMatch(/⚑ colour FFFFFF, not a theme colour/u);
  // White on the card's accent1 reads: no departure from the class's dark words is named.
  expect(opened).not.toMatch(/⚑ in colour FFFFFF where the deck's .* in colour tx1$/mu);
});

it("still names words whose hex is no theme colour", async () => {
  const file = written("Strandline two.pptx", survey("FEFEFA"));
  expect((await openedAsMade(file)).exit).toBe(0);
  expect(readFileSync(slidePath(file, 4), "utf8")).toMatch(/⚑ colour FEFEFA, not a theme colour/u);
});
