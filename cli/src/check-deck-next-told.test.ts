// ao check on slides put in another order whose notes or words lead into the slide that came next before.
import { afterEach, describe, expect, it } from "vitest";
import { checkLines } from "./testing/check-lines.ts";
import { removeCopies } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

/** Each slide's title, its line and its notes. */
type Slide = readonly [string, string, string];
const OPENING: Slide = ["Breakwater works", "Spring to autumn", "Good morning, and thank you for the room."];
const WALLS: Slide = ["Quay walls", "Two of nine are cracked", "The two cracked walls close first. Next we move on to the cranes."];
const CRANES: Slide = ["The cranes", "The north one waits for a part", "It has waited since May. Next: dredging, which needs the tide."];
const DREDGING: Slide = ["Dredging the channel", "It is silted to 4.1 m", "The boat is hired. That brings us to the budget."];
const BUDGET: Slide = ["Budget", "The board pays half", "The board has agreed to its half."];
const deck = (...slides: readonly Slide[]): Uint8Array =>
  smallDeck("Breakwater", slides.map(([title, line, notes]) => ({ layout: "Title Only" as const, pieces: [titleOf(title), boxOf("Said", 3, line)], notes: [notes] })));
const OLD = [OPENING, WALLS, CRANES, DREDGING, BUDGET];
const ledTo = ([title, line]: Slide, notes: string): Slide => [title, line, notes];

describe("ao check on words that lead into the next slide", () => {
  it("names those that the new order leaves untrue, with what follows now", async () => {
    expect(await checkLines(deck(OPENING, WALLS, DREDGING, CRANES, BUDGET), deck(...OLD))).toEqual([
      '- slides 2-4: they lead into a slide that no longer follows: the notes of slide 2 say "Next we move on to the cranes", and "Dredging the channel" follows it now; the notes of slide 3 say "That brings us to the budget", and "The cranes" follows it now; the notes of slide 4 say "Next: dredging, which needs the tide", and "Budget" follows it now. Let each lead into the slide that follows now.',
    ]);
  });

  it("names the one left where the others were put right, and one on the slide itself", async () => {
    const walls = ledTo(WALLS, "The two cracked walls close first. Next we move on to the dredging.");
    const cranes = ledTo(CRANES, "It has waited since May. Next: the budget.");
    expect(await checkLines(deck(OPENING, walls, DREDGING, cranes, BUDGET), deck(...OLD))).toEqual([
      '- slide 3: its notes say "That brings us to the budget", and "The cranes" follows it now. Let it lead into the slide that follows now.',
    ]);
    const shown: Slide = ["Quay walls", "Next: the cranes", ""];
    expect(await checkLines(deck(OPENING, shown, BUDGET), deck(OPENING, shown, CRANES, BUDGET))).toEqual([
      '- slide 2: it says "Next: the cranes", and "Budget" follows it now. Let it lead into the slide that follows now.',
    ]);
  });

  const DIVIDER: Slide = ["Part two", "What moves", ""];
  const LOOSE = ledTo(WALLS, "The crane crew helps with the walls. Next week the crew has the budget ready.");
  it.each<[string, readonly Slide[], readonly Slide[]]>([
    ["the order is as it was", [OPENING, WALLS, CRANES, DREDGING, BUDGET], OLD],
    ["a new slide stands between", [OPENING, WALLS, DIVIDER, CRANES, DREDGING, BUDGET], OLD],
    ["the old notes named no slide that followed", [OPENING, LOOSE, BUDGET, CRANES], [OPENING, LOOSE, CRANES, BUDGET]],
    ["the slide that is led into has a new title", [OPENING, WALLS, ["Lifting gear", CRANES[1], CRANES[2]], DREDGING, BUDGET], OLD],
  ])("is silent where %s", async (_, now, old) => {
    expect((await checkLines(deck(...now), deck(...old))).filter((l) => l.includes("follows"))).toEqual([]);
  });
});
