// What a person sees through, a fill or words of some opacity, is judged and said by the colour a viewer sees: a dark
// word on a pale tint of a dark colour reads, and is said to stand on the tint; words faded into the slide do not.
import { afterEach, expect, it } from "vitest";
import { removeCopies } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";
import { readFileSync } from "node:fs";
import { slidePath } from "./testing/deck-folder.ts";

afterEach(removeCopies);

/** Slide 2 with a drawing of these shapes: its text, and what the save said. */
async function drawn(...shapes: readonly string[]) {
  const { file, saved } = await newDeck(
    [
      '# slide · layout "Title Only"',
      "title: Tides at the bar",
      'drawing "Tides" · x 1.00 y 2.00 w 8.00 h 4.00',
      ...shapes.map((s) => `  ${s}`),
      "  alt: The tides",
    ].join("\n"),
  );
  return { saved, lines: readFileSync(slidePath(file, 2), "utf8").split("\n") };
}
const label = (x: number, words: string, more = ""): string =>
  `<text x="${x}" y="30" font-size="14" text-anchor="middle" ${more}>${words}</text>`;

it("words on a fill a person sees through stand on the colour seen there", async () => {
  const { saved, lines } = await drawn(
    '<rect x="0" y="0" width="150" height="50" fill="#102030" fill-opacity="0.1"/>',
    label(75, "Low water", 'fill="#102030"'),
    '<rect x="200" y="0" width="300" height="250" fill="#000000"/>',
    '<rect x="220" y="0" width="150" height="50" fill="#FFFFFF" opacity="0.2"/>',
    label(295, "High water", 'fill="#FFFFFF"'),
  );
  expect(saved).not.toMatch(/hard(?:ly)? (?:to )?read|its own fill colour/u);
  expect(lines.find((l) => l.endsWith(": Low water"))).toContain("words 102030 on E7E9EA");
  expect(lines.find((l) => l.endsWith(": High water"))).toContain(" on 333333");
});

it("words faded into the slide are named as hard to read, in the colour seen", async () => {
  const { saved, lines } = await drawn(label(200, "Slack water", 'fill="#102030" opacity="0.3"'));
  expect(lines.find((l) => l.includes(": Slack water"))).toContain("words B7BCC1 on FFFFFF");
  expect(saved).toMatch(/text box: ⚑ these words are hard to read, at 1\.9 to 1/u);
});
