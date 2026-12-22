// On a new deck's content slides everything starts on one line from the top down: the title's mark, the title's words,
// a bullet, a table, the takeaway's band, a card and a text box typed at that edge.
import { afterEach, describe, expect, it } from "vitest";
import { removeCopies } from "./testing/files.ts";
import { inkLefts, layoutNamed, newDeck } from "./testing/new-deck.ts";

afterEach(removeCopies);

const EDGE = 0.6;
/** The takeaway's words: its band starts at the edge, as its box does. */
const IN_BAND = 0.8;

const SLIDES = [
  ["a table over a takeaway", "Content and Takeaway", ["content:", "  | Kiln | Firings |", "  | North | 12 |", "takeaway: The north kiln does most of the work"], [EDGE, IN_BAND, EDGE]],
  ["bullets", "Title and Content", ["content:", "  • Line the north kiln again", "  • Sell the small one"], [EDGE, EDGE]],
  ["cards", "Title and Content", ["content: pieces · row", "  - heading: Line it", "    text: Two weeks cold", "  - heading: Sell it", "    text: One buyer has asked"], [EDGE, EDGE]],
  ["a text box at the edge", "Title Only", ["text box · x 0.60 y 2.00 w 5.00 h 0.50: Prices are from the spring list"], [EDGE, EDGE]],
] as const;

describe("a content slide of a new deck", () => {
  it.each(SLIDES)("starts %s where its title and the title's mark start", async (_, layout, lines, at) => {
    const { file } = await newDeck([`# slide · layout "${layout}"`, "title: Which kiln to keep", ...lines].join("\n"));
    const mark = /name="Title Mark".*?<a:off x="(\d+)"/su.exec(layoutNamed(file, layout))?.[1];
    // The slide number stands on the right.
    const lefts = inkLefts(file, 2).filter((x) => x < 6);
    expect({ mark: Number(mark) / 914_400, lefts }).toEqual({ mark: EDGE, lefts: at });
  });
});
