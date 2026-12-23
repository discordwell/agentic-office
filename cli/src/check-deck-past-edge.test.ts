// ao check on words of a deck past the slide's edge: the place or the width that brings their box inside the slide's
// margin, done as said, leaves nothing to say; and a box that is nowhere on the slide is called that.
import { afterEach, expect, it } from "vitest";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

async function findings(...pieces: readonly GPiece[]): Promise<string[]> {
  const deck = smallDeck("Orchard", [{ layout: "Title Only", pieces: [titleOf("Baskets picked by the end of October"), ...pieces] }]);
  const { text } = await runAo(["check", written("Orchard.pptx", deck)], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
const source = (x: number, w = 5.6, h = 0.5): GPiece => ({ ...boxOf("Source", 6, "Source: the picking book of the yard, 1 August to 31 October", { size: 14 }), box: box(x, 6, w, h) });
const numbersOf = (line: string | undefined, said: RegExp): number[] => (said.exec(line ?? "") ?? [`none in: ${line ?? ""}`]).slice(1).map(Number);

it("names the place that ends the box at the slide's margin", async () => {
  const [line, ...rest] = await findings(source(9.3));
  expect(rest).toEqual([]);
  const [x = 99] = numbersOf(line, /its words run [\d.]+ in past the slide's right edge\. Set its left edge at ([\d.]+) in, not 9\.30 in\.$/u);
  expect(x).toBeLessThan(13.33 - 5.6);
  expect(await findings(source(x))).toEqual([]);
});

it("names a width and a height where a piece stands in that place", async () => {
  const count = { ...boxOf("Count", 6, "Counted on the first of November", { size: 14 }), box: box(5.6, 6, 3.4, 0.5) };
  const [line, ...rest] = await findings(source(9.3), count);
  expect(rest).toEqual([]);
  const [w = 99, h = 0] = numbersOf(line, /Set its width at ([\d.]+) in, not 5\.60 in, and its height at ([\d.]+) in, not 0\.50 in\.$/u);
  expect(9.3 + w).toBeLessThan(13.33);
  expect(await findings(source(9.3, w, h), count)).toEqual([]);
});

it("says of a box that is nowhere on the slide that nobody sees it, and asks for no smaller text", async () => {
  expect(await findings(source(-6.2))).toEqual([
    '- slide 1, text box "Source: the picking book of the yard, 1…": it stands wholly off the slide, left of it: no viewer sees its words, and whoever opens the file does. Take it out, or move it onto the slide if it is to be seen.',
  ]);
});
