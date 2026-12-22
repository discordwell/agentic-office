// Cards of a new deck whose lines give each one its number, in a deck made in the look of one whose cards number
// themselves: the number stands once on each card, where the other deck's has it and counted as it counts, whatever way
// the lines count. Where the other deck's cards show no number, it leads the card's heading. Read from the saved file.
import { writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterAll, beforeAll, describe, expect, test } from "vitest";
import type { PieceModel } from "@agentic-office/service/core/pml";
import { ao } from "./testing/deck-folder.ts";
import { drawnDeck } from "./testing/drawn-deck.ts";
import { removeCopies, written } from "./testing/files.ts";
import { savedDeck } from "./testing/foot.ts";
import { freeFile } from "./testing/like-deck.ts";

afterAll(removeCopies);

const every = (ps: readonly PieceModel[]): PieceModel[] => ps.flatMap((p) => [p, ...every(p.children)]);
const lines = (p: PieceModel): string[] => (p.text?.paragraphs ?? []).map((q) => q.runs.map((r) => ("text" in r ? r.text : "")).join(""));
const HEADS = ["Feed", "Watch", "Split"];
const row = (title: string, key: string, counts: readonly string[]): string =>
  `# slide · layout "Title and cards"\ntitle: ${title}\ncontent: pieces\n${counts.map((c, i) => `  - ${key}: ${c}\n    heading: ${HEADS[i]}\n    text: Sugar water in May.\n`).join("")}`;

type Deck = ReturnType<typeof savedDeck>;
/** The words of slide `i`'s own pieces, its number aside. */
const words = (deck: Deck, i: number): string[] => every(deck.deck.slides[i]?.pieces ?? []).filter((p) => p.placeholder === null).flatMap(lines).filter((t) => t !== "");

async function made(from: Uint8Array, slides: readonly string[]): Promise<Deck> {
  const file = freeFile("Hives.pptx");
  expect(await ao("new", file, "--like", written("Loom.pptx", from))).toMatchObject({ exit: 0 });
  slides.forEach((text, i) => writeFileSync(join(`${file}.ao`, "slides", `0${i + 1}.md`), text));
  expect(await ao("save", file)).toMatchObject({ exit: 0 });
  return savedDeck(file);
}

describe("a number typed on each of the deck's own cards, which number themselves", () => {
  let deck: Deck;
  beforeAll(async () => {
    const slides = [row("Labels as it counts", "label", ["I", "II", "III"]), row("Labels in figures", "label", ["1", "2", "3"]), row("Figures", "stat", ["01", "02", "03"]), row("Labels that say more", "label", ["1 May", "2 June", "3 July"])];
    deck = await made(drawnDeck({ numbered: true }), slides);
  }, 60_000);

  const counts = (i: number): string[] => words(deck, i).filter((t) => /^[IVX\d]+$/u.test(t)).sort();

  test.each([
    [1, "labels in the deck's own numerals"],
    [2, "labels in figures"],
    [3, "a figure on each"],
  ])("slide %i, %s: each card shows its number once, as the deck counts", (n) => {
    expect(counts(n - 1)).toEqual(["I", "II", "III"]);
  });

  test("a label that says more than a number stays", () => {
    expect(words(deck, 3)).toEqual(expect.arrayContaining(["1 May", "2 June", "3 July"]));
  });
});

test("a number typed on each card of a deck whose cards show none leads the card's heading", async () => {
  const deck = await made(drawnDeck(), [row("Three jobs", "label", ["1", "2", "3"])]);
  expect(words(deck, 0).filter((t) => t !== "Sugar water in May.")).toEqual(["1. Feed", "2. Watch", "3. Split"]);
});
