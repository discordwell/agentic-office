// ao check on rows whose labels stand at the top of their cells and whose figures at the foot, lines apart.
import { afterEach, expect, it } from "vitest";
import { XSheet, type XStyle } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NOTE = "Bought at the spring market, with the trays the two of us carried home, and paid for in coins on the day.";

/** Sheet "Seeds": a kind, what it cost, and in `noted` rows a note of three lines in a column 34 wide. */
function seeds(kind: XStyle, cost: XStyle, noted: readonly number[] = [2, 3, 5]): string {
  const s = new XSheet("Seeds");
  s.cols.push({ min: 1, max: 1, width: 14 }, { min: 2, max: 2, width: 10 }, { min: 3, max: 3, width: 34 });
  s.line(1, 1, [{ v: "Kind" }, { v: "Cost" }, { v: "Note" }]);
  for (const [k, name] of ["Marrow", "Chard", "Sorrel", "Radish"].entries())
    s.line(k + 2, 1, [{ v: name, s: kind }, { v: 3 + k, s: cost }, { v: noted.includes(k + 2) ? NOTE : "Kept from last year", s: { wrap: true, vertical: "top" } }]);
  return bookFile("Seeds.xlsx", [s]);
}
async function lines(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("at the foot"));
}
const TOP = { vertical: "top" } as const;

it("names the rows where a label and its figure stand lines apart", async () => {
  const said =
    '- sheet "Seeds", rows 2 to 3 and 5: what belongs together does not stand on one line: A2 is at the top of its row and B2 at the foot, a line or more lower. Give all cells of rows 2 to 5 the same vertical alignment, "top", and leave the rest of each cell\'s alignment as it is: row 4 comes apart too once a text there wraps.';
  expect(await lines(seeds(TOP, {}))).toEqual([said]);
  expect(await lines(seeds(TOP, {}), seeds(TOP, TOP))).toEqual([said]);
  expect(await lines(seeds(TOP, {}, [2, 3, 4, 5]))).toEqual([expect.stringContaining("Give all cells of these rows the same vertical alignment")]);
});

it("says nothing where the short cells stand alike, one stands in the middle, one row alone is so, or it was so before", async () => {
  expect(await lines(seeds(TOP, TOP))).toEqual([]);
  expect(await lines(seeds({}, {}))).toEqual([]);
  expect(await lines(seeds(TOP, { vertical: "center" }))).toEqual([]);
  expect(await lines(seeds(TOP, {}, [3]))).toEqual([]);
  expect(await lines(seeds(TOP, {}), seeds(TOP, {}, [2, 3]))).toEqual([]);
});
