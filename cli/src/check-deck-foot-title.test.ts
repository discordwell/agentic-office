// ao check on a deck given another title on its first slide while the line along every slide still says the old one.
import { afterEach, expect, it } from "vitest";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { checkLines } from "./testing/check-lines.ts";
import { removeCopies } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const foot = (text: string): GPiece => ({ ...boxOf("Foot", 7, text, { size: 10 }), box: box(0.6, 7, 6, 0.3) });
const PARTS = ["Why sheds burn", "Doors and bolts", "Lamps and cables", "Who to call"];
const deck = (title: string, line: string, more: string = "For the growers of the lower valley"): Uint8Array =>
  smallDeck("Sheds", [
    { layout: "Title Only", pieces: [titleOf(title), boxOf("Under", 3, more), foot(line)] },
    ...PARTS.map((p) => ({ layout: "Title Only" as const, pieces: [titleOf(p), boxOf("Text", 3, `${p}: what to look at first`), foot(line)] })),
  ]);
const OLD = deck("Dry Sheds and Safe Lamps", "DRY SHEDS • SAFE LAMPS");

it("names the line along the slides that keeps the deck's old title", async () => {
  expect(await checkLines(deck("A Day on Wiring", "DRY SHEDS • SAFE LAMPS"), OLD)).toEqual([
    `- the slides: the line along 5 of them still says "DRY SHEDS • SAFE LAMPS", the title that the deck had: its first slide says "A Day on Wiring" now. Write the new title there, or say in your reply that the line keeps the old one.`,
  ]);
});

it("says nothing where the line went with the title, where the first slide still says the old one, or where the line never was the title", async () => {
  expect(await checkLines(deck("A Day on Wiring", "A DAY ON WIRING"), OLD)).toEqual([]);
  expect(await checkLines(deck("A Day on Wiring", "DRY SHEDS • SAFE LAMPS", "From the course Dry Sheds and Safe Lamps"), OLD)).toEqual([]);
  expect(await checkLines(deck("A Day on Wiring", "The Growers' Society"), deck("Dry Sheds and Safe Lamps", "The Growers' Society"))).toEqual([]);
});
