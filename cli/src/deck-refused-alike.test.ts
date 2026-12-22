// What a save does not write is told once a cause: lines of a slide's file refused for one reason are one entry that
// names each line, and the first line of the receipt still counts each. Another layout for a slide whose title an arrow
// joins is refused with the arrow and what to write in its place.
import { afterEach, expect, it } from "vitest";
import { ao, edit, pieceAdded } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { anchorAt, chartOpened, joined, step } from "./testing/flow-chart.ts";

afterEach(removeCopies);

it("names lines refused for one reason in one entry, and one refused for another in its own", async () => {
  const file = await chartOpened([step("card the wool", 1, 2), step("lay the batt", 4, 2)]);
  pieceAdded(
    file,
    1,
    ["rounded rectangle: wet the felt", "rounded rectangle: roll the mat", "rounded rectangle: full the mat", "hexagon · x 7.00 y 2.00 w 1.60 h 0.80 · glows: dry it"].join("\n"),
  );
  edit(file, 1, /: lay the batt$/u, (l) => l.replace("y 2.00", "y 2.50"));
  const { exit, text } = await ao("save", file);
  expect(exit).toBe(1);
  expect(text).toContain("1 change written, 4 not.");
  expect(text).toMatch(/^- slides\/01-\w+\.md lines \d+, \d+ and \d+: not written: .*give its line a box/mu);
  expect(text.match(/give its line a box/gu)).toHaveLength(1);
  expect(text).toMatch(/^- slides\/01-\w+\.md line \d+: not written: "glows" is no fact a new hexagon takes/mu);
});

it("names the arrow another layout would leave behind, and the line that makes it again", async () => {
  const file = await chartOpened([step("card the wool", 1, 3), joined("Title 1", "card the wool", [1.8, 1.8, 0, 1.2], { sites: [2, 0] })]);
  const arrow = anchorAt(file, / arrow from /u);
  edit(file, 1, /^# /u, (l) => l.replace('layout "Title Only"', 'layout "Title Slide"'));
  const { exit, text } = await ao("save", file);
  expect(exit).toBe(1);
  expect(text).toContain(`is joined by ${arrow}, which this would leave behind: delete its line, save, and write it again after it, \`arrow from {…} to {…}\``);
});
