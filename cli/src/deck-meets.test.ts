// Where words meet what a master draws, on a generated deck whose master draws a see-through picture at x 0 y 6.50
// in, 13.33 × 1.00 in: a band from y 6.90 in, and right of x 10.66 in a mark from its top. A line of words from y
// 6.45 to 6.75 in, from x 8.10 in past x 10.66, meets only the mark: the line names that span.
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { masterPictureOn, wordsBoxOn } from "./testing/deck-ink.ts";
import { generatedDeck } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { bandPng } from "./testing/png.ts";

afterEach(removeCopies);

describe("words over what a master draws", () => {
  it("names where the words' ink meets the drawing's ink, not the drawing's whole frame", async () => {
    const bytes = masterPictureOn(generatedDeck("briefing.6"), bandPng(200, 100, 40, 160));
    const words = "Words by the band reaching the mark";
    const file = written("Deck.pptx", wordsBoxOn(bytes, 1, { x: 8, y: 6.4 }, 0, words));
    await ao("open", file);
    const line = readFileSync(slidePath(file, 1), "utf8")
      .split("\n")
      .find((l) => l.endsWith(`: ${words}`));
    const m =
      /· words over the master's picture, where the inks meet at x (\d+\.\d\d) y (\d+\.\d\d) w (\d+\.\d\d) h (\d+\.\d\d),/u.exec(
        line ?? "",
      );
    const [x, y, w, h] = [m?.[1], m?.[2], m?.[3], m?.[4]].map(Number);
    expect({
      // The mark's left edge, 160 of 200 columns across the picture; the picture's top; the line's foot.
      from: [x, y, h],
      // Within the words, which end short of the picture's right edge.
      within: (w ?? 0) > 0 && (x ?? 0) + (w ?? 0) <= 13.33,
    }).toEqual({ from: [10.66, 6.5, 0.25], within: true });
  });
});
