// ao check on words of a deck that run off the band they are drawn on, or stand under a piece in front of them: one
// line, whose mend, done as said, leaves nothing to say.
import { afterEach, expect, it } from "vitest";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

async function findings(...pieces: readonly GPiece[]): Promise<string[]> {
  const deck = smallDeck("Yard", [{ layout: "Title Only", pieces: [titleOf("What waits in the yard"), ...pieces] }]);
  const { text } = await runAo(["check", written("Yard.pptx", deck)], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
const filled = (name: string, at: ReturnType<typeof box>, rgb: string, text?: string): GPiece => ({
  ...{ kind: "shape", name, box: at, fill: { rgb } },
  ...(text === undefined ? {} : { body: { paras: [{ runs: [{ text, size: 12, color: { rgb: "202020" } }] }] } }),
});
const lane = (name: string, y: number): GPiece => filled(name, box(0.7, y, 9, 1.1), "DDE6EE");
const words = (y: number, size: number, text: string, autofit: "none" | "grow" = "grow"): GPiece => ({ kind: "shape", name: "Words", textBox: true, box: box(0.9, y, 5, 1), body: { autofit, paras: [{ runs: [{ text, size }] }] } });
const LONG = "Carry the ladders in, oil the shears, rake the leaves off the paths, lay the last of the apples on straw, close the lower gate, and hang the baskets up in the shed by the brook before the first hard frost comes down from the hills";
const numbersOf = (line: string | undefined, said: RegExp): number[] => (said.exec(line ?? "") ?? [`none in: ${line ?? ""}`]).slice(1).map(Number);

it.each<["none" | "grow", RegExp]>([
  ["grow", /past the foot of the band they are drawn on, the rectangle\. Set its text at (\d+) pt, not 16 pt, to keep them on it, as a band [\d.]+ in taller would run onto the rectangle\.$/u],
  ["none", /its words run [\d.]+ in past their box\. Set its text at (\d+) pt, not 16 pt, to keep its words inside\.$/u],
])("names the size that keeps words on their band once, and nothing that they run into under it (%s)", async (autofit, said) => {
  const slide = (size: number): GPiece[] => [lane("Upper", 2), words(2.05, size, LONG, autofit), lane("Lower", 3.15), { ...boxOf("Next", 3, "Sweep the loft", { size: 16 }), box: box(0.9, 3.2, 5, 0.5) }];
  const [line, ...rest] = await findings(...slide(16));
  expect(rest).toEqual([]);
  const [size = 16] = numbersOf(line, said);
  expect(await findings(...slide(size))).toEqual([]);
});

it("says of words in Cambria why a drawing may show them fit", async () => {
  const slide = (font: string): GPiece[] => {
    const own = words(2.05, 16, LONG, "none");
    return [lane("Upper", 2), { ...own, body: { autofit: "none", paras: [{ runs: [{ text: LONG, size: 16, font }] }] } } as GPiece];
  };
  const [line] = await findings(...slide("Cambria"));
  expect(line).toMatch(/its words run [\d.]+ in past their box, in Cambria's own widths: the Caladea that Debian and Ubuntu draw in its place is narrower, so a drawing made there may show them fit\. Set its /u);
  expect((await findings(...slide("Calibri")))[0]).toMatch(/its words run [\d.]+ in past their box\. /u);
});

it("names a line of small print that its band's foot cuts through, and none that stands off it by its tails", async () => {
  const slide = (y: number): GPiece[] => [filled("Head", box(0.7, 2, 9, 0.5), "DDE6EE"), { ...words(y, 12, "Sweep the loft"), box: box(0.9, y, 5, 0.3) }, lane("Lower", 2.53)];
  // One line of 12 pt is 0.2 in high, 0.05 in under its box's top.
  const [line, ...rest] = await findings(...slide(2.36));
  expect(rest).toEqual([]);
  const [top = 2.36] = numbersOf(line, /its words run 0\.1\d in past the foot of the band they are drawn on, the rectangle\. Set its top at ([\d.]+) in, not 2\.36 in, which stands its words whole on that band\.$/u);
  for (const y of [top, 2.31]) expect(await findings(...slide(y))).toEqual([]);
});

it("tells a word that has no free place on its band to be moved, not to be parted over two slides", async () => {
  const slide = (y: number): GPiece[] => [lane("Upper", 2), lane("Lower", 3.12), filled("Step", box(0.9, 2.42, 1.6, 0.56), "FFFFFF", "Oil"), { ...words(y, 12, "Yes"), box: box(1, y, 1, 0.3) }];
  const [line] = await findings(...slide(2.95));
  expect(line).toMatch(/past the foot of the band they are drawn on, the rectangle\. Move it onto that band, clear of what stands there, or set its text smaller, as a band [\d.]+ in taller would run onto the rectangle\.$/u);
});

it("says nothing of a row of shapes that all stand across the foot of a band", async () => {
  const slide = (...tops: readonly number[]): GPiece[] => [lane("Upper", 2), ...tops.map((y, k) => filled(`Step ${k + 1}`, box(1 + 2 * k, y, 1.6, 0.7), "FFFFFF", "Check that the order is within thirty days"))];
  expect(await findings(...slide(2.75, 2.8, 2.78))).toEqual([]);
  expect(await findings(...slide(2.75, 2.2, 2.2))).toEqual([expect.stringContaining("past the foot of the band")]);
});

it("names a box by its words as a person reads them", async () => {
  const linked: GPiece = { kind: "shape", name: "Words", box: box(0.9, 2, 2, 0.4), fill: { rgb: "DDE6EE" }, body: { paras: [{ runs: [{ text: "The loft\tand ", size: 16 }, { text: "the slip at the quay, with all that lies in them", size: 16, underline: true, link: { url: "https://heronrowers.example/loft" } }] }] } } as GPiece;
  expect(await findings(linked)).toEqual([expect.stringMatching(/"The loft and the slip at the quay/u)]);
});

it("names the place that stands a shape whole on its band", async () => {
  const slide = (y: number): GPiece[] => [
    lane("Upper", 2),
    lane("Lower", 3.12),
    filled("Step", box(1, y, 1.6, 0.7), "FFFFFF", "Check that the order is within thirty days"),
  ];
  const [line, ...rest] = await findings(...slide(2.75));
  expect(rest).toEqual([]);
  const [top = 2.75] = numbersOf(line, /past the foot of the band they are drawn on, the rectangle\. Set its top at ([\d.]+) in, not 2\.75 in, which stands it whole on that band\.$/u);
  expect(await findings(...slide(top))).toEqual([]);
});

it("names the move of a shape whose edge covers the first letter of some words", async () => {
  const slide = (x: number): GPiece[] => [{ ...words(2, 16, "Oil the shears"), box: box(1.5, 2, 5, 0.6) }, filled("Mark", box(x, 2, 0.6, 0.6), "A03030")];
  const [line, ...rest] = await findings(...slide(1.04));
  expect(rest).toEqual([]);
  const [x = 1.04] = numbersOf(line, /^- slide 1, text box "Oil the shears": the rectangle is drawn in front of its words and covers [\d.]+ × [\d.]+ in of them\. Move the rectangle left [\d.]+ in: its left edge at ([\d.]+) in, not 1\.04 in\.$/u);
  expect(await findings(...slide(x))).toEqual([]);
});

it("moves a shape off words that it covers a part of, and sends behind them only one that they all stand on", async () => {
  const slide = (top: number, at = box(1.2, top, 0.8, 0.6)): GPiece[] => [{ ...words(3, 16, "Oil the shears and hang the baskets up"), box: box(1.5, 3, 5, 0.6) }, filled("Mark", at, "F0D0A0")];
  const [line, ...rest] = await findings(...slide(3));
  expect(rest).toEqual([]);
  const [top = 3] = numbersOf(line, /: it hides words of the text box "Oil the shears and hang the baskets up", [\d.]+ × [\d.]+ in of it\. Set its top at ([\d.]+) in, not 3\.00 in\.$/u);
  expect(await findings(...slide(top))).toEqual([]);
  expect((await findings(...slide(3, box(1.3, 2.9, 5.4, 0.8)))).join("\n")).toMatch(/Send it behind the text box "Oil the shears and hang the baskets up"\.$/u);
});

it("takes a panel for the band of words that end a hair past its side", async () => {
  const slide = (past: number): GPiece[] => {
    const right: GPiece = { kind: "shape", name: "Words", textBox: true, box: box(2, 2.2, 5, 0.6), body: { autofit: "grow", paras: LONG.split(", ").map((text) => ({ align: "r", runs: [{ text, size: 16 }] })) } };
    return [filled("Panel", box(1.8, 2, 5.1 - past, 1.6), "DDE6EE"), right];
  };
  for (const past of [0, 0.02]) expect((await findings(...slide(past))).join("\n")).toMatch(/^- .*: its words run [\d.]+ in past the foot of the band they are drawn on, the rectangle\./u);
});

it("takes a band that fades out before its foot for none that words run off, and one whose foot shows for one", async () => {
  const pieces = [filled("Panel", box(0.7, 2, 9, 1.1), "DDE6EE"), words(2.05, 16, LONG)];
  const faded = async (head: string, foot: string, up: boolean): Promise<string[]> => {
    const stops = (up ? [foot, head] : [head, foot]).map((c, k) => `<a:gs pos="${k * 100_000}">${c}</a:gs>`).join("");
    const fill = `<a:gradFill><a:gsLst>${stops}</a:gsLst><a:lin ang="${up ? 16_200_000 : 5_400_000}" scaled="0"/></a:gradFill>`;
    const deck = partsRewritten(smallDeck("Yard", [{ layout: "Title Only", pieces: [titleOf("What waits in the yard"), ...pieces] }]), (d) => d.slides.map((x) => x.part), (xml) => xml.replace('<a:solidFill><a:srgbClr val="DDE6EE"/></a:solidFill>', fill));
    const { text } = await runAo(["check", written("Yard.pptx", deck)], { PATH: "" });
    return text.split("\n").filter((l) => l.startsWith("- "));
  };
  const [amber, white, thin] = ['<a:srgbClr val="FFA900"/>', '<a:srgbClr val="FFFFFF"/>', '<a:srgbClr val="FFA900"><a:alpha val="3000"/></a:srgbClr>'];
  for (const up of [true, false]) {
    for (const foot of [white, thin]) expect(await faded(amber, foot, up)).toEqual([]);
    expect(await faded(white, amber, up)).toEqual([expect.stringContaining("past the foot of the band they are drawn on, the rectangle.")]);
  }
});
