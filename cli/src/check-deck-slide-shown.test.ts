// ao check on a slide that was hidden and shows now: a loss where the slide is as it was, as in a deck put together
// anew, and the change's own doing where the slide was written for the show.
import { afterEach, expect, it } from "vitest";
import type { GSlide } from "@agentic-office/bench/generator/pptx";
import { checkLines } from "./testing/check-lines.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies } from "./testing/files.ts";
import { contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const slide = (title: string, ...lines: string[]): GSlide => ({ layout: "Title and Content", pieces: [titleOf(title), contentOf(lines)] });
const OPEN = slide("Moorings", "Forty berths, all let", "Two cranes");
function deck(hidden: boolean, title: string, ...lines: string[]): Uint8Array {
  const shown = smallDeck("Yard", [OPEN, slide(title, ...lines)]);
  return hidden ? partsRewritten(shown, (d) => d.slides.slice(-1).map((s) => s.part), (x) => x.replace("<p:sld ", '<p:sld show="0" ')) : shown;
}
const was = deck(true, "books", "Fenn 2019, Ropes and knots", "Orme 2021, Quays");

it("names one whose words are as they were", async () => {
  expect(await checkLines(deck(false, "books", "Fenn 2019, Ropes and knots", "Orme 2021, Quays"), was)).toEqual([
    '- slide 2 "books": what kept it hidden is gone.',
  ]);
});

it("says nothing of one that the change wrote for the show", async () => {
  expect(await checkLines(deck(false, "Books", "Fenn, Y. (2019). Ropes and knots.", "Orme, H. (2021). Quays."), was)).toEqual([]);
});
