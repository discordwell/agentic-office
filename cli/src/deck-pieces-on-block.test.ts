// Pieces in a place their layout draws a dark block under, as a new deck's place for one large figure has, stand on the
// block with no card of their own, their words light; a piece that asks for a look of its own still has its card.
import { afterEach, describe, expect, it } from "vitest";
import { removeCopies } from "./testing/files.ts";
import { newDeck, slideXml } from "./testing/new-deck.ts";

afterEach(removeCopies);

const slide = (...lines: string[]): string =>
  ['# slide · layout "Big Number"', "title: The well is deep enough", ...lines, "takeaway: It held through August."].join("\n");
/** The shapes of slide 2 that hold one of these words, and those that hold none and are drawn with a fill. */
async function drawn(text: string, words: RegExp): Promise<{ saved: string; said: string[]; filled: string[] }> {
  const { file, saved } = await newDeck(text);
  const shapes = slideXml(file, 2).split(/<p:sp>/u).slice(1);
  const fill = (s: string): boolean => /<a:solidFill>/u.test(/<p:spPr>.*?<\/p:spPr>/su.exec(s)?.[0] ?? "");
  return { saved, said: shapes.filter((s) => words.test(s)), filled: shapes.filter(fill) };
}
const colours = (shapes: readonly string[]): string[] =>
  [...new Set(shapes.flatMap((s) => [...s.matchAll(/<a:rPr[^>]*>.*?<a:schemeClr val="(\w+)"/gsu)].map((m) => m[1] ?? "")))].sort();

describe("pieces on a layout's dark block", () => {
  it("has a lone figure and its words light on the block, in no card", async () => {
    const d = await drawn(slide("content: pieces · row", "  - stat: 41 m", "    text: down to the water, measured in May"), /41 m|down to the water/u);
    expect(d.filled).toEqual([]);
    expect(colours(d.said)).toEqual(["accent2", "bg1"]);
    expect(d.saved).not.toContain("⚑");
  });

  it("has several figures, and a timeline's steps, on it so too", async () => {
    const three = await drawn(slide("content: pieces · row", "  - stat: 41 m", "    text: deep", "  - stat: 9 l", "    text: a minute", "  - stat: 3", "    text: pumps"), /41 m|deep|minute|pumps/u);
    expect(three.filled).toEqual([]);
    expect(colours(three.said)).toEqual(["accent2", "bg1"]);
    const steps = await drawn(slide("content: pieces · timeline", "  - heading: May", "    text: Dug", "  - heading: June", "    text: Lined"), /May|Dug|June|Lined/u);
    expect(colours(steps.said)).toEqual(["bg1"]);
    expect(three.saved + steps.saved).not.toContain("⚑");
  });

  it("keeps the card a piece asks for", async () => {
    const d = await drawn(slide("content: pieces · row", "  - stat: 41 m", "    text: down to the water", "    tone: accent"), /41 m/u);
    expect(d.filled).toHaveLength(1);
  });
});
