// ao check on a deck whose slides were made wider and its layouts left as they were, as a script leaves a template it
// sets the slide's width of alone.
import { afterEach, describe, expect, it } from "vitest";
import type { GSlide } from "@agentic-office/bench/generator/pptx";
import { checkLines } from "./testing/check-lines.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies } from "./testing/files.ts";
import { boxOf, contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const slide = (title: string, ...more: GSlide["pieces"]): GSlide => ({
  layout: "Title and Content",
  pieces: [titleOf(title), contentOf(["It goes where people want to go", "It is back before the school bus"]), ...more],
});
const deck = (...slides: GSlide[]): Uint8Array => smallDeck("Ferry", slides);
/** The deck with its slides `cx` wide, and nothing else changed. */
const wide = (bytes: Uint8Array, cx = 16_256_000): Uint8Array =>
  partsRewritten(bytes, (d) => [d.part], (xml) => xml.replace(/(<p:sldSz\b[^>]*\bcx=")\d+/u, `$1${cx}`));

const THREE = [slide("Why it runs"), slide("Fares"), slide("Piers")];
const LINE =
  "- the slide layouts: on all 3 slides the title and the text stand in the left 75% and the rest is empty, as they are drawn for a slide 13.33 in wide and the slides are 17.78 in wide. Multiply by 1.333 the left edge and the width of each place that the slide master and its layouts set themselves (a:xfrm), as the others follow the master";

describe("ao check on a deck with slides wider than its layouts", () => {
  it("names it once, with the slides it shows on and what to multiply", async () => {
    expect(await checkLines(wide(deck(...THREE)))).toEqual([`${LINE}.`]);
    expect(await checkLines(wide(deck(...THREE)), deck(...THREE))).toEqual([`${LINE}, or make the slides 13.33 in wide again.`]);
  });

  it("says nothing where the slides are as wide as their layouts, nor of what the old deck had", async () => {
    expect(await checkLines(deck(...THREE))).toEqual([]);
    expect(await checkLines(wide(deck(...THREE, slide("Crew"))), wide(deck(...THREE)))).toEqual([]);
  });

  it("says nothing where the slides' own pieces fill what the layouts leave and no title is centred", async () => {
    const beside = { ...boxOf("Office", 2, "Ticket office"), box: { x: 14_000_000, y: 2_000_000, w: 2_000_000, h: 500_000 } } as GSlide["pieces"][number];
    expect(await checkLines(wide(deck(slide("Why it runs", beside), slide("Fares", beside))))).toEqual([]);
  });
});
