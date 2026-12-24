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
    expect(await checkLines(deck(2, 5))).toEqual([`- slides 2 and 5: they stand ${NONE}. Put slide 2 in "Now", as the slides beside it are; put slide 5 in "Next", as the slides beside it are.`]);
    expect(await checkLines(deck(3, 4, 5))).toEqual([`- slides 3-5: they stand ${NONE}. Put them in "Now", as the slides beside them are, or in a section of their own.`]);
  });

  it("names the section each was in, for a slide that the old deck had", async () => {
    expect(await checkLines(deck(4), deck())).toEqual([`- slide 4: it stands ${NONE}. Put it back in "Next".`]);
    const after = sorted([FARES, PIERS, CREW, WINTER, DOCK, REPAIRS], [1, 2, 3], [6]);
    expect(await checkLines(after, deck())).toEqual([`- slides 4 and 5: they stand ${NONE}. Put them in "Next", where slide 4 was.`]);
    const added = sorted([FARES, DOCK, PIERS, CREW, WINTER, REPAIRS], [1, 3, 4], [6]);
    expect(await checkLines(added, deck())).toEqual([`- slides 2 and 5: they stand ${NONE}. Put slide 2 in "Now", as the slides beside it are; put slide 5 back in "Next".`]);
  });

  it("gives a chapter that starts with a divider slide, as the other sections do, a section of its own by its name", async () => {
    const divider = (title: string): GSlide => ({ layout: "Section Header", pieces: [titleOf(title)] });
    const old = [divider("1. Boats"), FARES, PIERS, divider("2. People"), CREW, WINTER];
    const now = [...old.slice(0, 3), divider("2. Repairs"), REPAIRS, DOCK, divider("3. People"), CREW, WINTER];
    const line = `- slides 4-6: they stand ${NONE}. Give them a section of their own, "Repairs", between "Now" and "Next" in the list of sections, <p14:sectionLst> in ppt/presentation.xml, as the deck's other chapters have.`;
    expect(await checkLines(sorted(now, [1, 2, 3], [7, 8, 9]), sorted(old, [1, 2, 3], [4, 5, 6]))).toEqual([line]);
    const inside = `- slides 4-6: they are a chapter with a divider slide of its own and stand in the section "Now". Give them a section of their own, "Repairs", between "Now" and "Next" in the list of sections, <p14:sectionLst> in ppt/presentation.xml, as the deck's other chapters have.`;
    expect(await checkLines(sorted(now, [1, 2, 3, 4, 5, 6], [7, 8, 9]), sorted(old, [1, 2, 3], [4, 5, 6]))).toEqual([inside]);
  });

  it("names sections that the deck lists in another order than their slides", async () => {
    const line = `- the sections "Now" and "Next": the list of sections that PowerPoint shows beside the slides has them in this order, and their slides stand in another: slides 3-5 and slides 1 and 2. Put them in the order of their slides in that list, <p14:sectionLst> in ppt/presentation.xml.`;
    const moved = sorted([WINTER, REPAIRS, FARES, PIERS, CREW], [3, 4, 5], [1, 2]);
    expect(await checkLines(moved, deck())).toEqual([line]);
    expect(await checkLines(moved, moved)).toEqual([]);
  });

  it("names in one line the sections that list slides taken out of the deck, and none that listed them before", async () => {
    const [one, both] = [sorted(ALL, [1, 2, 3, 6], [4, 5]), sorted(ALL, [1, 2, 3, 6], [4, 5, 7, 8])];
    const fix = "out of the list of sections, <p14:sectionLst> in ppt/presentation.xml.";
    expect(await checkLines(one, deck())).toEqual([`- the section "Now": it lists a slide that is not in the deck, id 261. Take that ${fix}`]);
    expect(await checkLines(both, deck())).toEqual([`- the file: its sections "Now" and "Next" list 3 slides that are not in the deck, id 261, 262 and 263. Take them ${fix}`]);
    expect(await checkLines(one, one)).toEqual([]);
  });

  it("names the sections that are gone with their list, and none that nobody gave a name", async () => {
    const named = (...names: readonly string[]): Uint8Array => smallDeck("Ferry", [FARES, PIERS, CREW].slice(0, 1 + names.length), [], [], names.map((name, i) => ({ name, slides: [i] })));
    expect(await checkLines(smallDeck("Ferry", [FARES, PIERS, CREW]), named("Default Section", "Next"))).toEqual(['- the deck: the section "Next" is gone.']);
    expect(await checkLines(smallDeck("Ferry", [FARES, PIERS]), named("Untitled Section"))).toEqual([]);
  });

  it("says nothing of a deck whose sections hold them all or none, or that had some outside before", async () => {
    expect(await checkLines(deck())).toEqual([]);
    expect(await checkLines(deck(1, 2, 3, 4, 5))).toEqual([]);
    expect(await checkLines(deck(2, 5), deck(2))).toEqual([]);
  });
});
