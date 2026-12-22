// A new deck's content starts right under the room its titles have: a title of one line leaves less than 0.8 in of
// empty slide over the content, and a title of two lines still ends above it. Measured on the slides' own ink.
import { afterEach, expect, it } from "vitest";
import { fitSlide, packMetrics } from "@agentic-office/service/core/fit";
import { removeCopies } from "./testing/files.ts";
import { newDeck, slideOf } from "./testing/new-deck.ts";

afterEach(removeCopies);

const ONE = "Two kilns stand idle";
const TWO = "The second kiln stands idle for eleven weeks a year because the wood arrives too late in spring";

/** The empty space between the ink of slide n's title and the ink of what is under it, in inches. */
function gapUnderTitle(file: string, n: number): number {
  const { model, slide } = slideOf(file, n);
  const [title, next] = fitSlide(model, slide, packMetrics())
    .pieces.flatMap((e) => (e.ink === null ? [] : [e.ink]))
    .sort((a, b) => a.y - b.y);
  if (title === undefined || next === undefined) throw new Error(`slide ${n} has no title over other ink`);
  return (next.y - title.y - title.h) / 914_400;
}

it("leaves no wide gap under a title of one line, and keeps a title of two lines above the content", async () => {
  const body = ["content:", "  • Dry the wood under cover", "  • Order it in autumn"].join("\n");
  const table = ["content: table", "  | Kiln | Weeks idle |", "  | East | 11 |", "  | West | 4 |"].join("\n");
  const slides = [ONE, TWO].flatMap((title) =>
    [body, table].map((c) => `# slide · layout "Title and Content"\ntitle: ${title}\n${c}`),
  );
  const { file } = await newDeck(...slides);
  const [oneBody = 9, oneTable = 9, twoBody = 0, twoTable = 0] = [2, 3, 4, 5].map((n) => gapUnderTitle(file, n));
  expect([oneBody < 0.8, oneTable < 0.8, twoBody > 0, twoTable > 0]).toEqual([true, true, true, true]);
});
