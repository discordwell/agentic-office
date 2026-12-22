// A badge on the top edge of a card shows as a badge: in a column its card stands far enough under the one above for the
// badge to stand clear of that, and on a card in the badge's own colour it takes another.
import { afterEach, describe, expect, it } from "vitest";
import { removeCopies } from "./testing/files.ts";
import { newDeck, slideOf } from "./testing/new-deck.ts";

afterEach(removeCopies);

interface Part {
  readonly top: number;
  readonly foot: number;
  readonly fill: string;
}

/** The cards of slide 2 and their badges, each from the top, in inches, with their fills. */
function parts(file: string): { readonly cards: Part[]; readonly badges: Part[] } {
  const group = slideOf(file, 2).slide.pieces.flatMap((p) => p.children);
  const boxes = group
    .filter((p) => p.geometry === "roundRect")
    .map((p) => ({ top: p.box.y / 914_400, foot: (p.box.y + p.box.h) / 914_400, fill: JSON.stringify(p.fill) }))
    .sort((a, b) => a.top - b.top);
  return { cards: boxes.filter((b) => b.foot - b.top > 0.5), badges: boxes.filter((b) => b.foot - b.top <= 0.5) };
}

const cards = (arrange: string, tone: string): string =>
  `content: pieces · ${arrange}\n` +
  ["Mend the weir", "Clear the race"]
    .map((heading, i) => `  - badge: Job ${i + 1}\n    heading: ${heading}\n    text: Before the first frost\n    tone: ${tone}`)
    .join("\n");

describe.each(["Closing", "Title and Content"])("on a slide of %s", (layout) => {
  it.each(["accent", "dark", "tint"])("badges stand clear of the cards above and of their own, %s ones", async (tone) => {
    const { file } = await newDeck(`# slide · layout "${layout}"\ntitle: Two jobs\n${cards("column", tone)}`);
    const { cards: made, badges } = parts(file);
    expect([made.length, badges.length]).toEqual([2, 2]);
    expect((badges[1]?.top ?? 0) - (made[0]?.foot ?? 0)).toBeGreaterThan(0.1);
    expect(badges.map((b, i) => b.fill === made[i]?.fill)).toEqual([false, false]);
  });
});
