// A dash alone on its line starts a card, whose words are the lines under it, as a list of keyed lines is often typed;
// the next one starts the next card. One with nothing under it is refused with the line to write.
import { appendFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck, slideXml } from "./testing/new-deck.ts";

afterEach(removeCopies);

const CARDS = [
  "  -",
  "    icon: clock",
  "    stat: 71%",
  "    text: of pots glazed within a week",
  "  - ",
  "    icon: users",
  "    stat: 9",
  "    text: hours a week at the kiln",
];
const wordsOf = (xml: string): string[] => [...xml.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((m) => m[1] ?? "");

describe("a dash alone on its line", () => {
  it("is a card of the lines under it on a new slide", async () => {
    const { file, saved } = await newDeck(
      ['# slide · layout "Title and Content"', "title: Most pots are glazed in a week", "content: pieces · row", ...CARDS].join("\n"),
    );
    expect(saved).toContain("2 pieces composed on the slide");
    expect(saved).not.toContain("Not written");
    const words = wordsOf(slideXml(file, 2));
    expect(words).toEqual(expect.arrayContaining(["71%", "of pots glazed within a week", "9", "hours a week at the kiln"]));
    expect(words).not.toContain("-");
  });

  it("is a card of the lines under it on a slide the deck has", async () => {
    const { file } = await newDeck('# slide · layout "Title Only"\ntitle: Most pots are glazed in a week');
    appendFileSync(slidePath(file, 2), `${["pieces · row", ...CARDS].join("\n")}\n`);
    const saved = await ao("save", file);
    expect(saved.text).toContain("2 pieces composed on the slide");
    expect(saved.text).not.toContain("Not written");
  });

  it("with nothing under it is refused with the line to write", async () => {
    const { saved } = await newDeck(
      ['# slide · layout "Title and Content"', "title: Most pots are glazed in a week", "content: pieces · row", "  - heading: Two hands", "  -"].join("\n"),
    );
    expect(saved).toContain("line 5: not written: a `-` with nothing under it: write the card's words, as `- heading: Words`, or delete the line");
  });
});

it("a key a card does not take is refused with the line that says it", async () => {
  const { saved } = await newDeck(
    ['# slide · layout "Title and Content"', "title: The year ahead", "content: pieces · timeline", "  - when: March", "    heading: The vote", "  - label: June", "    heading: First firing"].join("\n"),
  );
  expect(saved).toContain("`when:` is not a piece's key: write `label: March`");
});
