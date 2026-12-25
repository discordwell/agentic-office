// ao check on a column that names each line's row in another sheet, counted by a script from another start.
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

/** The bill's lines, under a title, an empty row and the headings in row 3: the first is on row 4. */
const BILL = ["KRT-20815", "KRT-20822", "KRT-20829", "KRT-20836", "KRT-20843", "KRT-20850", "KRT-20857"];
const FIRST = 4;
function bill(): XSheet {
  const s = new XSheet("Carter's bill");
  s.cols.push({ min: 1, max: 2, width: 16 });
  s.line(1, 1, [{ v: "Crates carried in June" }]);
  s.line(3, 1, [{ v: "Crate" }, { v: "Charge" }]);
  for (const [k, v] of BILL.entries()) s.line(FIRST + k, 1, [{ v }, { v: 4 + k }]);
  return s;
}

/** The lines put in doubt, each with its row in the bill as the script counted it, `by` off. */
function doubts(by: number, heading = "Bill row", of: readonly number[] = [0, 1, 3, 4, 6]): XSheet {
  const s = new XSheet("In doubt");
  s.cols.push({ min: 1, max: 3, width: 16 });
  s.line(1, 1, [{ v: heading }, { v: "Crate" }, { v: "Charge" }]);
  for (const [k, n] of of.entries()) s.line(k + 2, 1, [{ v: FIRST + n + by }, { v: BILL[n] ?? "" }, { v: 4 + n }]);
  return s;
}

async function lines(put: XSheet, was: readonly XSheet[] = [bill()]): Promise<string[]> {
  const { text } = await runAo(["check", bookFile("Bill, in doubt.xlsx", [bill(), put]), "--against", bookFile("Bill.xlsx", [...was])], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("lines found in sheet"));
}

it("names row numbers that are all as far off the lines they point to", async () => {
  expect(await lines(doubts(1))).toEqual([
    `- sheet "In doubt", column A: "Bill row" is 1 too high on all 5 lines found in sheet "Carter's bill": "KRT-20815" stands on row 4 there, not 5. Take 1 off each, and put right alike any row that a text of the sheet names.`,
  ]);
  expect(await lines(doubts(-1))).toEqual([expect.stringContaining("is 1 too low on all 5 lines")]);
});

it("says nothing of rows that are right, of a count of the list's own lines, of a few, of another number, or of what stood so", async () => {
  expect(await lines(doubts(0))).toEqual([]);
  // 1, 2, 3 for the lines under the headings, and 2, 3, 4 as in a text file that begins with them.
  expect(await lines(doubts(1 - FIRST))).toEqual([]);
  expect(await lines(doubts(2 - FIRST))).toEqual([]);
  expect(await lines(doubts(1, "Bill row", [0, 1, 3]))).toEqual([]);
  expect(await lines(doubts(1, "Crates"))).toEqual([]);
  expect(await lines(doubts(1), [bill(), doubts(1)])).toEqual([]);
});
