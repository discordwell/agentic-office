// The words of a flow chart's shapes are measured in the part of the shape PowerPoint gives them, a diamond's middle
// half: a decision's line says what they do there, a word too long for it is said to break, and a question that fills
// it is not said to leave its box empty.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { chartOpened, lineIn, step } from "./testing/flow-chart.ts";

afterEach(removeCopies);

/** A chart's save with these lines typed at its slide's end. */
async function typed(...lines: readonly string[]): Promise<{ readonly file: string; readonly text: string }> {
  const file = await chartOpened([step("card the wool", 0.6, 2)]);
  const path = slidePath(file, 1);
  writeFileSync(path, readFileSync(path, "utf8").replace(/^notes \{/mu, `${lines.join("\n")}\nnotes {`));
  return { file, text: (await ao("save", file)).text };
}

it("is sure where the words of a decision and of a start break, and calls no question's diamond empty", async () => {
  const { file, text } = await typed(
    "diamond · x 3.00 y 2.00 w 2.40 h 1.80 · fill accent1 · words FFFFFF · text 16 pt: Do we have the wool?",
    "flow chart terminator · x 6.00 y 2.40 w 2.00 h 1.00 · text 16 pt: Take in the wool",
  );
  expect(text).not.toContain("words fill");
  expect(text).not.toContain("line breaks unsure");
  expect(await lineIn(file, /: Do we have the wool\?$/u)).toMatch(/^diamond · .* · fits/u);
});

it("says a word too long for a diamond's middle breaks there, with the width that keeps it whole", async () => {
  const { file, text } = await typed("diamond · x 3.00 y 2.00 w 1.60 h 1.40 · text 14 pt: Waterproof?");
  const wide = /⚑ "Waterproof\?" breaks "Waterproof" inside the word, .*; `w (\S+)` keeps it whole/u.exec(text)?.[1] ?? "";
  expect(Number(wide)).toBeGreaterThan(2);
  const path = slidePath(file, 1);
  writeFileSync(path, readFileSync(path, "utf8").replace("w 1.60 h 1.40", `w ${wide} h 1.40`));
  expect((await ao("save", file)).text).toContain("No fault new since ao open is left in the file.");
});
