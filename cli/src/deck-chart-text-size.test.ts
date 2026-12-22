// A chart of half its slide or more, in a new deck, has labels and axis words of 16 to 18 pt, which a room can read,
// and less only where its own words would run into each other.
import { afterEach, describe, expect, it } from "vitest";
import { removeCopies } from "./testing/files.ts";
import { newDeck, partOf } from "./testing/new-deck.ts";

afterEach(removeCopies);

const chart = (kind: string, categories: readonly string[], values: readonly number[], ...more: readonly string[]): string =>
  [`chart ${kind}`, `  categories: ${categories.join(" · ")}`, `  series "Pots": ${values.join(" · ")}`, ...more, "  alt: Pots made"].join("\n");
const POTS = chart("column", ["May", "June", "July"], [210, 240, 260]);
const slide = (layout: string, ...lines: readonly string[]): string => [`# slide · layout "${layout}"`, "title: Pots a week", ...lines].join("\n");

/** The least text size of the deck's one chart, in points. */
async function least(text: string): Promise<number> {
  const { file } = await newDeck(text);
  return Math.min(...[...partOf(file, "/ppt/charts/chart1.xml").matchAll(/ sz="(\d+)"/gu)].map((m) => Number(m[1]))) / 100;
}

describe("the words of a new chart", () => {
  it("are 18 pt across the whole slide", async () => {
    expect(await least(slide("Title and Content", `content: ${POTS}`))).toBe(18);
  });

  it("are 16 pt on half of it, and over a line to remember", async () => {
    expect(await least(slide("Two Content", "left:", "  - June was best", `right: ${POTS}`))).toBe(16);
    expect(await least(slide("Content and Takeaway", `content: ${POTS}`, "takeaway: June was the best month"))).toBe(16);
  });

  it("are less where a name would run into the next", async () => {
    const names = ["Stoneware mugs", "Earthenware dishes", "Commemorative plates", "Watering jugs", "Candlesticks", "Butter crocks", "Terracotta planters", "Bird-baths"];
    expect(await least(slide("Two Content", "left:", "  - June was best", `right: ${chart("column", names, [9, 8, 7, 6, 5, 4, 3, 2])}`))).toBe(14);
  });

  it("are less where the numbers of an axis that runs across would", async () => {
    const names = Array.from({ length: 9 }, (_, i) => `The kiln at bay ${i + 1} of the east yard`);
    const values = names.map((_, i) => 21_000 + i * 2_000);
    const size = await least(slide("Title and Content", `content: ${chart("bar", names, values, "  number format: £#,##0")}`));
    expect(size).toBeGreaterThanOrEqual(14);
    expect(size).toBeLessThan(18);
  });
});
