// Guards which old slide ao check holds a new one against: the one it was, wherever it stands now, and never one that
// was taken out only because the new slide stands in its place.
import { afterEach, describe, expect, it } from "vitest";
import { box, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import { editedPart } from "./testing/book-part.ts";
import { checkLines } from "./testing/check-lines.ts";
import { removeCopies } from "./testing/files.ts";
import { contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const slide = (title: string, line: string, ...pieces: GPiece[]): GSlide => ({ layout: "Title and Content", pieces: [titleOf(title), contentOf([line]), ...pieces] });
const table = (rows: string[][]): GPiece => ({ kind: "table", name: "Table", box: box(1, 4, 8, 1.6), rows });
const OTHERS = [slide("1. Fares", "Adults pay four and children go free"), slide("2. Piers", "North has four berths and south has nine"), slide("5. Crew", "Six on each boat and one ashore")];
const COSTS = "Paint and rope take most of what the winter costs";
const COSTED = [["Item", "Cost"], ["Paint", "1,240"], ["Rope", "310"]];

/** The deck with its slides' ids in the file as these, as a program keeps them that takes slides out and brings some in. */
const withIds = (slides: readonly GSlide[], ids: readonly number[]): Uint8Array =>
  editedPart(smallDeck("Ferry", slides), "ppt/presentation.xml", (xml) => ids.reduce((x, id, i) => x.replace(`<p:sldId id="${256 + i}"`, `<p:sldId id="new${id}"`), xml).replaceAll('id="new', 'id="'));

const [FARES, PIERS, CREW] = OTHERS as [GSlide, GSlide, GSlide];
const was = withIds([FARES, PIERS, slide("3. Costs", COSTS, table(COSTED)), CREW], [256, 257, 258, 259]);

describe("ao check of a deck whose slides moved", () => {
  it("names what a slide lost that stands elsewhere now with another number and other words", async () => {
    const now = withIds([FARES, PIERS, CREW, slide("6. Costs", "Paint takes most of what the winter costs")], [256, 257, 259, 258]);
    expect(await checkLines(now, was)).toEqual([expect.stringMatching(/^- slide 4 "6\. Costs", slide 3 before: the table "Item Cost Paint 1,240 Rope 310" is gone/u)]);
  });

  it("says nothing of a slide that was taken out where another was brought in at its place", async () => {
    expect(await checkLines(withIds([FARES, PIERS, slide("3. Structure", "Timber frames on a concrete base"), CREW], [256, 257, 300, 259]), was)).toEqual([]);
  });

  it("takes a title that was only a number for the title it is, and says nothing of a page number where it got words", async () => {
    const titled = (title: string): Uint8Array => withIds([FARES, slide(title, "North has four berths and south has nine"), CREW], [256, 257, 259]);
    expect(await checkLines(titled("What the piers hold"), titled("2"))).toEqual([]);
  });
});
