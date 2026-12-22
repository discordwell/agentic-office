// Shapes whose boxes overlap where the shapes themselves do not are no fault, and words in them are read against the
// shape behind.
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";

afterEach(removeCopies);

const drawn = async (...lines: readonly string[]) => {
  const { file, saved } = await newDeck(
    ['# slide · layout "Title Only"', "title: A tide table", 'drawing "Tides" · x 1.00 y 2.00 w 8.00 h 5.00', ...lines, "  alt: The tides of a day", ""].join("\n"),
  );
  return { saved, slide: readFileSync(slidePath(file, 2), "utf8") };
};

const label = (x: number, y: number, words: string, fill = "white"): string =>
  `  <text x="${x}" y="${y}" font-size="14" text-anchor="middle" fill="${fill}">${words}</text>`;

/** What a save or a slide says of a piece drawn over words, or of words hard to read. */
const FAULTS = /⚑|in front of|words under/u;

/** The line that ends in the words. */
const factsOf = (slide: string, words: string): string => slide.split("\n").find((l) => l.endsWith(`: ${words}`)) ?? "";

describe("a drawing of shapes that touch", () => {
  it("says nothing of a square cut from corner to corner, nor of petals turned round a middle", async () => {
    const { saved, slide } = await drawn(
      '  <polygon points="0,0 280,0 0,280" fill="#14304A"/>',
      label(200, 60, "Out"),
      '  <polygon points="290,6 290,286 10,286" fill="#7A3B12"/>',
      label(230, 200, "Back"),
      ...[0, 60, 120, 180, 240, 300].map((a) => `  <ellipse cx="440" cy="90" rx="26" ry="70" transform="rotate(${a} 440 180)" fill="#14304A"/>`),
      label(518, 140, "Nesna"),
      label(362, 226, "Lurøy"),
    );
    expect(saved).not.toMatch(FAULTS);
    expect(slide).not.toMatch(FAULTS);
  });

  it("names a quarter that does lie over words", async () => {
    const { saved } = await drawn(
      label(270, 100, "Ebb and flow", "tx1"),
      '  <path d="M 180 20 A 160 160 0 0 1 340 180 L 220 180 A 40 40 0 0 0 180 140 Z" fill="#14304A"/>',
    );
    expect(saved).toMatch(/freeform.*: in front of text box \{\w+\}, overlapping it by [\d.]+ × [\d.]+ in, covering its text/u);
  });

  it("gives words with no colour typed the one that reads where they stand, beside a quarter or on it", async () => {
    const { slide } = await drawn(
      '  <path d="M 0 0 A 200 200 0 0 1 200 200 L 0 200 Z" fill="#14304A"/>',
      '  <text x="176" y="24" font-size="14" text-anchor="middle">Slack</text>',
      '  <text x="70" y="150" font-size="14" text-anchor="middle">Spring</text>',
      '  <ellipse cx="420" cy="100" rx="30" ry="100" transform="rotate(45 420 100)" fill="#14304A"/>',
      '  <text x="370" y="60" font-size="14" text-anchor="middle">Neap</text>',
    );
    expect(slide).not.toMatch(FAULTS);
    expect(factsOf(slide, "Slack")).not.toMatch(/words /u);
    expect(factsOf(slide, "Neap")).not.toMatch(/words /u);
    expect(factsOf(slide, "Spring")).toMatch(/words bg1 on 14304A/u);
  });
});
