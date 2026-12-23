// ao check on a picture of a slide that a change drew wider or taller than its image is.
import { afterEach, expect, it } from "vitest";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

/** A round mark on an image twice as wide as high, `w` by `h` inches on the slide. */
const deck = (w: number, h: number): Uint8Array => {
  const mark: GPiece = { kind: "picture", name: "Mark", alt: "The guild's mark", box: box(1, 2, w, h), media: 0 };
  return smallDeck("Guild", [{ layout: "Title Only", pieces: [titleOf("The guild"), mark] }], [{ w: 80, h: 40, bands: ["FFFFFF", "C55A11"], disc: "14304A" }]);
};
async function said(now: Uint8Array, old: Uint8Array | null): Promise<string[]> {
  const against = old === null ? [] : ["--against", written("Guild, as it was.pptx", old)];
  const { text } = await runAo(["check", written("Guild.pptx", now), ...against], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("as its image is"));
}

it("names one out of its proportions, with the width or height and the crop that keep them", async () => {
  expect(await said(deck(6, 2), deck(4, 2))).toEqual([
    '- slide 1, the picture "Mark": it is drawn 1.50 times as wide as its image is. Make it 4.00 in wide at its height of 2.00 in, or crop it top 16.7% bottom 16.7% to keep its place.',
  ]);
  expect(await said(deck(4, 3), null)).toEqual([
    '- slide 1, the picture "Mark": it is drawn 1.50 times as high as its image is. Make it 2.00 in high at its width of 4.00 in, or crop it left 16.7% right 16.7% to keep its place.',
  ]);
});

it("says nothing of one that keeps them, is off by little, or that the old deck drew so", async () => {
  expect(await said(deck(6, 3), deck(4, 2))).toEqual([]);
  expect(await said(deck(4.2, 2), deck(4, 2))).toEqual([]);
  expect(await said(deck(6, 2), deck(6, 2))).toEqual([]);
  expect(await said(deck(5, 2), deck(6, 2))).toEqual([]);
});
