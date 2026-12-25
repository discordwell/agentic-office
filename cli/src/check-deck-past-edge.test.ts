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

const LONG = `Source: the picking book of the yard and of the two orchards beyond the river, 1 August to 31 October${", counted by hand each evening".repeat(2)}`;
const long = (w: number, h: number, size: number, wrap?: "none"): GPiece => ({
  ...boxOf("Source", 6, LONG),
  ...{ box: box(0.9, 6, w, h), body: { paras: [{ runs: [{ text: LONG, size }] }], ...(wrap === undefined ? {} : { autofit: "grow", wrap }) } },
});

it("asks words that do not wrap to do so, with the width and the height they take then", async () => {
  const [line, ...rest] = await findings(long(12.1, 0.32, 18, "none"));
  expect(rest).toEqual([]);
  const said = /past the slide's right edge\. Let its words wrap \(python-pptx: text_frame\.word_wrap = True\), and set its width at ([\d.]+) in, not 12\.10 in, and its height at ([\d.]+) in, not 0\.32 in\.$/u;
  const [w = 99, h = 0] = numbersOf(line, said);
  expect(0.9 + w).toBeLessThan(13.33);
  expect(await findings(long(w, h, 18))).toEqual([]);
});

it("names the size that keeps them on their one line where a piece stands under them", async () => {
  const under = { ...boxOf("Count", 6, "Counted on the first of November", { size: 14 }), box: box(0.9, 6.45, 6, 0.4) };
  const [line, ...rest] = await findings(long(12.1, 0.32, 18, "none"), under);
  expect(rest).toEqual([]);
  const [pt = 0] = numbersOf(line, /past the slide's right edge\. Set its text at (\d+) pt, not 18 pt, to keep its words on the slide\.$/u);
  expect(await findings(long(12.1, 0.32, pt, "none"), under)).toEqual([]);
});
