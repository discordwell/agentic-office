// A deck of hundreds of slides opens whole: each slide with more words than one answer of the deck's reader holds.
import { readdirSync } from "node:fs";
import { join } from "node:path";
import { afterAll, expect, test } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterAll(removeCopies);

const SLIDES = 410;

test("a deck of 410 full slides is laid out, every slide of it", { timeout: 120_000 }, async () => {
  const words = "The ferry leaves at six and comes back at nine. ".repeat(180);
  const slides = Array.from({ length: SLIDES }, (_, i) => ({ layout: "Title Only" as const, pieces: [titleOf(`Sailing ${i + 1}`), boxOf("Log", 2, words, { size: 1 })] }));
  const file = written("Sailings.pptx", smallDeck("Sailings", slides));
  expect(await ao("open", file)).toMatchObject({ exit: 0 });
  expect(readdirSync(join(`${file}.ao`, "slides")).filter((f) => f.endsWith(".md"))).toHaveLength(SLIDES);
});
