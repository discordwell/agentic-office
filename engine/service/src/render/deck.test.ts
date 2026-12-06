// A deck's hidden slide on the drawn pages: a converter may draw it or leave it out, and each page names the slide it
// draws by its number in the deck, so a page after a slide left out is not taken for the one before.
import { describe, expect, test } from "vitest";
import { readDeckPages } from "./deck.ts";
import type { DeckLayout, DeckSlide } from "./deck-types.ts";
import type { DrawnPage } from "./facts.ts";

const page = (n: number): DrawnPage => ({
  page: n,
  w: 960,
  h: 540,
  lines: [],
  objects: [],
  cut: [],
});
const slide = (number: number, hidden: boolean): DeckSlide => ({
  anchor: `s000${number}`,
  number,
  hidden,
  pieces: [],
  anchors: [],
});
const DECK: DeckLayout = { slides: [slide(1, false), slide(2, true), slide(3, false)] };

describe("a deck whose second slide is hidden", () => {
  test("left out of the drawing: its two pages are slides 1 and 3, and one slide more is hidden", () => {
    const read = readDeckPages([page(1), page(2)], DECK);
    expect(read.legend.map((p) => p.slide)).toEqual([
      { number: 1, hidden: false },
      { number: 3, hidden: false },
    ]);
    expect(read.hidden).toEqual({ count: 1, drawn: false });
  });

  test("drawn: its second page is slide 2, marked hidden", () => {
    const read = readDeckPages([page(1), page(2), page(3)], DECK);
    expect(read.legend.map((p) => p.slide)).toEqual([
      { number: 1, hidden: false },
      { number: 2, hidden: true },
      { number: 3, hidden: false },
    ]);
    expect(read.hidden).toEqual({ count: 1, drawn: true });
  });
});
