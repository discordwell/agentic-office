// ao check on slides that stand in none of a deck's sections.
import { afterEach, describe, expect, it } from "vitest";
import type { GSlide } from "@agentic-office/bench/generator/pptx";
import { checkLines } from "./testing/check-lines.ts";
import { removeCopies } from "./testing/files.ts";
import { contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const SLIDES = ["Fares", "Piers", "Crew", "Winter", "Repairs"].map((t): GSlide => ({ layout: "Title and Content", pieces: [titleOf(t), contentOf([`${t} of the ferry this year`])] }));
/** Three slides in "Now" and two in "Next", less those left `out` of both, counted from 1. */
const deck = (...out: number[]): Uint8Array => {
  const inside = (slides: number[]): number[] => slides.filter((i) => !out.includes(i + 1));
  return smallDeck("Ferry", SLIDES, [], [], [{ name: "Now", slides: inside([0, 1, 2]) }, { name: "Next", slides: inside([3, 4]) }]);
};

describe("ao check on slides outside the deck's sections", () => {
  it("names them with the section of the slide beside each", async () => {
    expect(await checkLines(deck(2))).toEqual(['- slide 2: it stands in none of the deck\'s sections. Put it in "Now", as the slides beside it are.']);
    expect(await checkLines(deck(2, 5), deck())).toEqual(['- slides 2 and 5: they stand in none of the deck\'s sections. Put slide 2 in "Now" and slide 5 in "Next", as the slides beside them are.']);
    expect(await checkLines(deck(1))).toEqual(['- slide 1: it stands in none of the deck\'s sections. Put it in "Now", as the slides beside it are.']);
  });

  it("says nothing of a deck whose sections hold them all or none, or that had some outside before", async () => {
    expect(await checkLines(deck())).toEqual([]);
    expect(await checkLines(deck(1, 2, 3, 4, 5))).toEqual([]);
    expect(await checkLines(deck(2, 5), deck(2))).toEqual([]);
  });
});
