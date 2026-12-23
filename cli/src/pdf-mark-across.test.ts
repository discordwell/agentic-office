// A page with a word set slantwise across it, as DRAFT is: its large letters are of none of the lines they stand on, so
// each line reads as it is printed, and no line runs over from one column to the other, in ao open.
import { readFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, turned, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const LEFT = ["The hoist is tried each spring by", "two of the yard's own men, and the", "sheet by its gate is signed by both", "of them before a load goes up on it", "or a boat is lifted off the slip."];
const RIGHT = ["The crane is let by the day, with", "its driver, to anybody who has a", "berth here, and to others when no", "berth holder has asked for it in", "the week before the day itself."];
const columns = Array.from({ length: 5 }, (_, n) => [LEFT, RIGHT].flatMap((c, side) => c.map((l, k) => words(72 + 200 * side, 200 + 14 * (5 * n + k), l)))).flat();
/** DRAFT from the foot of the text to its head, letter after letter. */
const mark = `0.8 g ${[..."DRAFT"].map((ch, k) => turned(120 + 55 * k, 480 - 55 * k, 45, ch, "B 90")).join(" ")} 0 g`;

it("reads the lines under a slanted mark as they are printed", async () => {
  const file = written("Yard rules.pdf", drawnPdf([[mark, ...columns]]));
  const { exit, text } = await runAo(["open", file], { PATH: "" });
  expect(exit, text).toBe(0);
  const page = readFileSync(`${file}.ao/pages/01.md`, "utf8").replace(/\s+/gu, " ");
  expect([...LEFT, ...RIGHT].filter((line) => page.split(line).length !== 6)).toEqual([]);
});
