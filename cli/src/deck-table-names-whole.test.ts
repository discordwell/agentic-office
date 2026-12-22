// A new table's short columns, names and prices, keep their words on one line while a column of longer text beside
// them has more room than they need: the text wraps, not the name. The columns of text wrap to about as many lines.
import { afterEach, describe, expect, it } from "vitest";
import { removeCopies } from "./testing/files.ts";
import { cellLines, newDeck } from "./testing/new-deck.ts";

afterEach(removeCopies);

const ROWS = [
  "Way | Price | Yearly cost | How it works | Main weakness",
  "A. Straw Collars | $700 | $180 (mostly new straw) | Volunteers tie straw round each stem before the first cold week | It rots in a wet winter, and mice move in by February",
  "B. Stonewarmer | $6,100 | $540 for gas | Pipes under the path keep the bed two degrees over the air | Loud when the pump starts, close to the reading room",
  "C. Winter Loan | $15,900 | $1,250 for heating | The pots spend the winter indoors, two streets away from the garden | Needs a van twice a year, nine people to lift, and a lease we have not seen",
];

describe("a new table with two columns of long text", () => {
  it("keeps the names and the prices on one line and wraps the text alike", async () => {
    const { file } = await newDeck(
      ['# slide · layout "Title and Content"', "title: Three ways to keep the roses", "content:", ...ROWS.map((r) => `  | ${r} |`)].join("\n"),
    );
    const lines = cellLines(file, 2);
    const most = (c: number): number => Math.max(...lines.map((r) => r[c] ?? 0));
    expect({
      names: lines.map((r) => r[0]),
      prices: lines.map((r) => r[1]),
      apart: Math.abs(most(3) - most(4)) <= 1,
    }).toEqual({ names: [1, 1, 1, 1], prices: [1, 1, 1, 1], apart: true });
  });
});
