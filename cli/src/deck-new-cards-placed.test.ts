// New cards and a new timeline with their slide's content area to themselves: the cards get air around their words,
// and the block stands near the middle of the area, a little higher, where it stood at the top over a slide's empty
// lower half. Cards beside other content, or in a box somebody typed, start where that box does. Boxes in inches as
// the slides' own lines give them.
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";

afterEach(removeCopies);

const CARDS = [
  "  - heading: Clay",
  "    text: Dug in March",
  "  - heading: Glaze",
  "    text: Mixed in April",
].join("\n");
const STEPS = [
  "  - heading: 4 March 2031",
  "    text: Clay dug",
  "  - heading: 2 May 2031",
  "    text: Kiln lit",
  "  - heading: 9 August 2031",
  "    text: First sale",
].join("\n");
const slide = (layout: string, content: string): string => `# slide · layout "${layout}"\ntitle: The year\n${content}`;

interface Span {
  readonly top: number;
  readonly foot: number;
}
/** The top and the foot of the group a slide's composed pieces stand in. */
function groupOn(file: string, n: number): Span {
  const text = readFileSync(slidePath(file, n), "utf8");
  const m = /^\{\w+\} group .*? y ([\d.]+) w [\d.]+ h ([\d.]+)/mu.exec(text);
  if (m === null) throw new Error(`slide ${n} has no group:\n${text}`);
  return { top: Number(m[1]), foot: Number(m[1]) + Number(m[2]) };
}

/** The content area of the starter's "Title and Content" and "Two Content" layouts. */
const AREA = { top: 1.65, foot: 6.55 };

describe("new cards and a new timeline", () => {
  it("stand near the middle of a content area they have to themselves, a little higher", async () => {
    const { file } = await newDeck(
      slide("Title and Content", `content: pieces · row\n${CARDS}`),
      slide("Title and Content", `content: pieces · timeline\n${STEPS}`),
    );
    const shares = [2, 3].map((n) => {
      const { top, foot } = groupOn(file, n);
      return (top - AREA.top) / (top - AREA.top + AREA.foot - foot);
    });
    expect(shares.map((s) => s > 0.3 && s < 0.5)).toEqual([true, true]);
  });

  it("start at the top of a place beside other content", async () => {
    const { file } = await newDeck(
      slide("Two Content", `left: pieces · column\n${CARDS}\nright:\n  • Two firings a year`),
    );
    expect(groupOn(file, 2).top).toBeCloseTo(AREA.top, 1);
  });

  it("start at the top of a box somebody typed", async () => {
    const { file } = await newDeck(
      slide("Title Only", `pieces · row · x 0.60 y 2.20 w 12.13 h 4.00\n${CARDS}`),
    );
    expect(groupOn(file, 2).top).toBeCloseTo(2.2, 1);
  });
});
