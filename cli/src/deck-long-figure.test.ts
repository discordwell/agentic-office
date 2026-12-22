// A card's figure is never set smaller than the heading under it: one of several words takes a second line, where it
// was shrunk to one line under the size of the heading. A short figure stays on its line, as large as before.
import { rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

/** The size in points the words are set at on slide 2 of a new deck with these three figures over a heading each. */
async function sizesOf(name: string, figures: readonly string[]): Promise<(words: string) => number> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const items = figures.flatMap((f, i) => [`  - stat: ${f}`, `    heading: Way ${i + 1} home`, "    text: Half a taxi round the bay", "    icon: ship"]);
  writeFileSync(
    join(`${file}.ao`, "slides", "01a.md"),
    ['# slide · layout "Title Only"', "title: Three ways home", "pieces · row · x 0.60 y 1.80 w 6.60 h 4.20", ...items, ""].join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  const xml = deckPart(file, "ppt/slides/slide2.xml");
  return (words) => Number(new RegExp(`<a:r><a:rPr[^>]* sz="(\\d+)"(?:(?!</a:r>).)*<a:t>${words}</a:t>`, "su").exec(xml)?.[1]) / 100;
}

describe("a card's figure over its heading", () => {
  it("of several words is as large as the heading, on two lines", async () => {
    const size = await sizesOf("Long.pptx", ["9,600 crowns", "7,100 crowns", "4,000 to 11,000 crowns a year"]);
    expect(size("4,000 to 11,000 crowns a year")).toBeGreaterThanOrEqual(size("Way 3 home"));
    expect(size("9,600 crowns")).toBe(size("4,000 to 11,000 crowns a year"));
  });

  it("of one word stays larger, on its line", async () => {
    const size = await sizesOf("Short.pptx", ["96", "71", "110"]);
    expect(size("110")).toBeGreaterThan(size("Way 3 home") * 1.5);
  });
});
