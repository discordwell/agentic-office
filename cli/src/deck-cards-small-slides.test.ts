// Cards on slides 5.63 in high, as a web editor makes them, take type as much smaller as their slide is, since it is
// shown as large as any: the options a person wrote fit there, and on a slide 7.5 in high.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

const OPTIONS = [
  "pieces · row · x 0.60 y 1.50 w 8.65 h 2.70",
  "  - stat: 9,600 crowns",
  "    heading: A: two late ferries",
  "    text: Runs at 20:10 and 22:15 on weekdays. Can start in May. No Saturday crossing.",
  "    icon: ship",
  "    badge: Recommended",
  "  - stat: 7,100 crowns",
  "    heading: B: a boat on call",
  "    text: Eight seats, 19:00 to 23:00, booked an hour ahead. One in three calls served.",
  "    icon: phone",
  "  - stat: 4,000 crowns",
  "    heading: C: taxi vouchers",
  "    text: The harbour pays half a taxi round the bay, for residents on a list.",
  "    icon: ticket",
];

/** A new deck of this slide size with the options on a slide, saved. */
async function saved(size: string) {
  const file = written("Late ferry.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const deck = join(`${file}.ao`, "deck.md");
  writeFileSync(deck, readFileSync(deck, "utf8").replace(/^slide size: .*$/mu, `slide size: ${size}`));
  expect((await ao("save", file)).exit).toBe(0);
  writeFileSync(join(`${file}.ao`, "slides", "01a.md"), ['# slide · layout "Title Only"', "title: Three ways home", ...OPTIONS, ""].join("\n"));
  return { file, ...(await ao("save", file)) };
}
/** The sizes the slide's words are set at, in points. */
const sizes = (xml: string): number[] => [...xml.matchAll(/ sz="(\d+)"/gu)].map((m) => Number(m[1]) / 100);

describe("three options with a figure, a heading, a sentence and an icon each", () => {
  it("are written on a slide 5.63 in high, no text of theirs under 10.5 pt but the badge's", async () => {
    const { file, exit, text } = await saved("10.00 × 5.63 in");
    expect(text).not.toContain("the least it takes");
    expect(exit).toBe(0);
    const xml = deckPart(file, "ppt/slides/slide2.xml");
    expect(xml).toContain("booked an hour ahead");
    const words = [...xml.matchAll(/<a:r>.*?<\/a:r>/gsu)].filter((m) => !m[0].includes("RECOMMENDED") && !m[0].includes("Recommended"));
    expect(Math.min(...words.flatMap((m) => sizes(m[0])))).toBeGreaterThanOrEqual(10.5);
  });

  it("are written in the same place of a slide 7.5 in high too, no text of theirs under 12 pt but the badge's", async () => {
    const { file, text } = await saved("13.33 × 7.50 in");
    expect(text).not.toContain("the least it takes");
    const words = [...deckPart(file, "ppt/slides/slide2.xml").matchAll(/<a:r>.*?<\/a:r>/gsu)].filter((m) => !/recommended/iu.test(m[0]));
    expect(Math.min(...words.flatMap((m) => sizes(m[0])))).toBeGreaterThanOrEqual(12);
  });
});
