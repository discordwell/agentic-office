// White words centred on an accent-filled card, as decks draw stat cards, read: a deck opened as it stands names no ⚑
// that calls them off their class's dark, left-aligned text. Words on a card too close to its fill to read keep their
// ⚑, and a hex that is no theme colour is still named.
import { readFileSync } from "node:fs";
import { box, writePptx, type GColor, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const title = (text: string): GPiece => ({
  kind: "shape",
  name: "Title 1",
  ph: { type: "title", idx: 0 },
  body: { paras: [{ runs: [{ text }] }] },
});

/** Three slides of dark, left-aligned words in a text box, then a card filled accent1 whose words are `color`. */
const counts = (color: GColor): Uint8Array => {
  const plain: GSlide[] = [2, 3, 4].map((n) => ({
    layout: "Title Only",
    pieces: [
      title(`Stannet count ${n}`),
      {
        kind: "shape",
        name: "TextBox 2",
        textBox: true,
        box: box(0.9, 2.6, 11.5, 1.0),
        body: { paras: [{ runs: [{ text: `Hulme nests at the ${n}th groyne`, size: 18 }] }] },
      },
    ],
  }));
  return writePptx({
    title: "Cormel counts",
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
      ...plain,
      {
        layout: "Title Only",
        pieces: [
          title("Cormel counts"),
          {
            kind: "shape",
            name: "Rounded Rectangle 2",
            geom: "roundRect",
            fill: { slot: "accent1" },
            box: box(0.9, 2.2, 3, 2.4),
            body: {
              paras: [
                { runs: [{ text: "41 nests", size: 36, bold: true, color }], align: "ctr" },
                { runs: [{ text: "on the breakwater", size: 16, color }], align: "ctr" },
              ],
            },
          },
        ],
      },
    ],
    charts: [],
    media: [],
  });
};

const opened = async (name: string, color: GColor): Promise<string> => {
  const file = written(name, counts(color));
  expect((await ao("open", file)).exit).toBe(0);
  return readFileSync(slidePath(file, 4), "utf8");
};

it("names no class colour or alignment ⚑ for white words centred on an accent card", async () => {
  for (const color of [{ slot: "bg1" }, { rgb: "FFFFFF" }] as const) {
    const card = await opened("Cormel counts.pptx", color);
    expect(card).toMatch(/rounded rectangle · .*words (?:bg1|FFFFFF) on accent1/u);
    // No ⚑ under either paragraph: the card's own ⚑ lines are of its slide's space.
    expect(card).not.toMatch(/^ {4}⚑/mu);
    expect(card).not.toMatch(/⚑ .*where the deck's other text boxes/u);
  }
});

it("still flags words on a card too close to its fill to read, and a hex that is no theme colour", async () => {
  expect(await opened("Cormel lost.pptx", { slot: "accent1" })).toMatch(
    /⚑ a viewer can hardly read these words, in nearly the colour behind them: write `words \w+` in its line/u,
  );
  expect(await opened("Cormel hex.pptx", { rgb: "FEFEFA" })).toMatch(/⚑ colour FEFEFA, not a theme colour/u);
});
