// ao check on slides that stand in none of a deck's sections.
import { afterEach, describe, expect, it } from "vitest";
import type { GSlide } from "@agentic-office/bench/generator/pptx";
import { checkLines } from "./testing/check-lines.ts";
import { removeCopies } from "./testing/files.ts";
import { contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const slide = (t: string): GSlide => ({ layout: "Title and Content", pieces: [titleOf(t), contentOf([`${t} of the ferry this year`])] });
const [FARES, PIERS, CREW, WINTER, REPAIRS, DOCK] = [slide("Fares"), slide("Piers"), slide("Crew"), slide("Winter"), slide("Repairs"), slide("Dock")];
const ALL = [FARES, PIERS, CREW, WINTER, REPAIRS];
/** The slides with these places, from 1, in "Now" and "Next". */
const sorted = (slides: readonly GSlide[], now: readonly number[], next: readonly number[]): Uint8Array =>
  smallDeck("Ferry", slides, [], [], [{ name: "Now", slides: now.map((i) => i - 1) }, { name: "Next", slides: next.map((i) => i - 1) }]);
/** Three slides in "Now" and two in "Next", less those left `out` of both. */
const deck = (...out: number[]): Uint8Array => sorted(ALL, [1, 2, 3].filter((i) => !out.includes(i)), [4, 5].filter((i) => !out.includes(i)));

const NONE = "in none of the deck's sections";

describe("ao check on slides outside the deck's sections", () => {
  it("names them with the section of the slide beside each", async () => {
    expect(await checkLines(deck(2))).toEqual([`- slide 2: it stands ${NONE}. Put it in "Now", as the slides beside it are.`]);
    expect(await checkLines(deck(1))).toEqual([`- slide 1: it stands ${NONE}. Put it in "Now", as the slides beside it are.`]);
    expect(await checkLines(deck(2, 5))).toEqual([`- slides 2 and 5: they stand ${NONE}. Put slide 2 in "Now" and slide 5 in "Next", as the slides beside them are.`]);
    expect(await checkLines(deck(3, 4, 5))).toEqual([`- slides 3-5: they stand ${NONE}. Put them in "Now", as the slides beside them are, or in a section of their own.`]);
  });

  it("names the section each was in, for a slide that the old deck had", async () => {
    expect(await checkLines(deck(4), deck())).toEqual([`- slide 4: it stands ${NONE}. Put it back in "Next".`]);
    const added = sorted([FARES, DOCK, PIERS, CREW, WINTER, REPAIRS], [1, 3, 4], [6]);
    expect(await checkLines(added, deck())).toEqual([`- slides 2 and 5: they stand ${NONE}. Put slide 5 back in "Next", and slide 2 in "Now", as the slides beside it are.`]);
  });

  it("says nothing of a deck whose sections hold them all or none, or that had some outside before", async () => {
    expect(await checkLines(deck())).toEqual([]);
    expect(await checkLines(deck(1, 2, 3, 4, 5))).toEqual([]);
    expect(await checkLines(deck(2, 5), deck(2))).toEqual([]);
  });
});
