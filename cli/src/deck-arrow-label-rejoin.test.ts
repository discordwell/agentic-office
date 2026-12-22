// An arrow with a label beside it that its line leads to another piece joins the sides the line names, as one with no
// label does, and its label goes with it.
import { afterEach, expect, it } from "vitest";
import { ao, edit } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { anchorAt, beside, chartOpened, joined, lineIn, step } from "./testing/flow-chart.ts";

afterEach(removeCopies);

it.each([2.9, 3, 3.2])("joins the side its line names, the piece's top at %f in", async (top) => {
  const file = await chartOpened([
    step("Card the wool", 4, 2),
    step("Wet the felt", 9, 5),
    step("Trim the edge", 5.49, top),
    joined("Card the wool", "Wet the felt", [4.8, 2.8, 4.2, 2.6], { sites: [2, 1] }),
    beside("No", 4.85, 2.82),
  ]);
  const [from, to] = [anchorAt(file, /: Card the wool$/u), anchorAt(file, /: Trim the edge$/u)];
  edit(file, 1, /\} arrow from /u, (l) => l.replace(/arrow from .*? · x [^·]*/u, `arrow from ${from} bottom to ${to} left `));
  const { exit, text } = await ao("save", file);
  expect(text).not.toMatch(/not written/iu);
  expect(exit).toBe(0);
  expect(await lineIn(file, /arrow from /u)).toMatch(/^arrow from \{\w+\} bottom to \{\w+\} left /u);
});
