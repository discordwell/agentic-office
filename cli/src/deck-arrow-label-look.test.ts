// The words typed on a new arrow's line are written whatever look they come in: that of the words by the slide's other
// arrows, bold or italic, or, by its first, a regular one, as words beside an arrow have where a slide's own bold note
// is of their size.
import type { GPiece } from "@agentic-office/bench/generator/pptx";
import { box } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, pieceAdded } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { anchorAt, beside, chartOpened, joined, lineIn, step } from "./testing/flow-chart.ts";

afterEach(removeCopies);

/** A text box of one line in a look of its own. */
const said = (text: string, x: number, y: number, look: { readonly bold?: true; readonly italic?: true }): GPiece => ({
  kind: "shape",
  name: text,
  textBox: true,
  box: box(x, y, 0.5, 0.3),
  body: { paras: [{ runs: [{ text, size: 12, ...look }] }] },
});
const filled = (x: GPiece): GPiece => (x.kind === "shape" ? { ...x, fill: { rgb: "E8EEF5" } } : x);
const boxes = [step("card the wool", 1, 2), step("wet the felt", 4, 2), step("roll the mat", 7, 2)].map(filled);
const first = joined("card the wool", "wet the felt", [2.6, 2.4, 1.4, 0]);
const at = (file: string, words: string): string => anchorAt(file, new RegExp(`: ${words}$`, "u"));

it.each([
  ["bold", { bold: true }, "**No**"],
  ["italic", { italic: true }, "*No*"],
] as const)("writes them %s where the words by the slide's other arrow are", async (_, look, shown) => {
  const file = await chartOpened([...boxes, first, said("Yes", 2.65, 2.08, look)]);
  pieceAdded(file, 1, `arrow from ${at(file, "wet the felt")} to ${at(file, "roll the mat")}: No`);
  const { exit, text } = await ao("save", file);
  expect(text).not.toContain("Not written");
  expect(exit).toBe(0);
  expect(await lineIn(file, /: \**No\**$/u)).toContain(`: ${shown}`);
});

it("writes them regular by a slide's first arrow, though a note of their size is bold", async () => {
  const file = await chartOpened([...boxes, said("Felt, week 2", 1, 6, { bold: true })]);
  pieceAdded(file, 1, `arrow from ${at(file, "wet the felt")} to ${at(file, "roll the mat")}: when dry`);
  const { exit, text } = await ao("save", file);
  expect(text).not.toContain("Not written");
  expect(exit).toBe(0);
  expect(await lineIn(file, /: \**when dry\**$/u)).toMatch(/: when dry$/u);
});

it("writes them in the bold their line gives them, by an arrow whose own words are plain", async () => {
  const file = await chartOpened([...boxes, first, beside("Yes", 2.65, 2.08)]);
  pieceAdded(file, 1, `arrow from ${at(file, "wet the felt")} to ${at(file, "roll the mat")}: **No**`);
  expect((await ao("save", file)).text).not.toContain("Not written");
  expect(await lineIn(file, /: \**No\**$/u)).toMatch(/: \*\*No\*\*$/u);
});
