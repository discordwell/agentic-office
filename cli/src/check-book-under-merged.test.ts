// ao check on words and figures that merged cells hide since rows went in or out and the merged ranges stayed.
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

type Row = readonly [season: string, what: string, pounds: number];
const ROWS: readonly Row[] = [["Autumn", "Picking", 900], ["", "Baskets", 120], ["Winter", "Pruning", 1200], ["", "Stakes", 340], ["Summer", "Water", 610], ["", "Nets", 280]];

/** Sheet "Costs": the rows under a heading, and these ranges merged. */
function costs(rows: readonly Row[], ...merges: readonly string[]): string {
  const s = new XSheet("Costs");
  s.cols.push({ min: 1, max: 3, width: 14 });
  s.line(1, 1, ["Season", "What", "Pounds"].map((v) => ({ v })));
  rows.forEach(([season, what, pounds], k) => s.line(k + 2, 1, [season === "" ? {} : { v: season }, { v: what }, { v: pounds }]));
  s.merges.push(...merges);
  return bookFile("Costs.xlsx", [s]);
}
const OLD = ["A2:A3", "A4:A5", "A6:A7"];
async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
const MOVED = "of which Excel shows the first cell alone: rows moved, and the merged cells stayed on their numbers. Give each merged range the rows it had before they moved (openpyxl's insert_rows and delete_rows leave them: unmerge first, merge again after).";

it("names what stands under merged cells since a row went in, or one was taken out", async () => {
  const more = ROWS.toSpliced(3, 0, ["", "Ladders", 75]);
  expect(await said(costs(more, ...OLD), costs(ROWS, ...OLD))).toEqual([`- sheet "Costs": A7 "Summer" does not show, as it stands under merged cells, A6:A7, ${MOVED}`]);
  const less = ROWS.toSpliced(3, 1);
  expect(await said(costs(less, ...OLD), costs(ROWS, ...OLD))).toEqual([`- sheet "Costs": A5 "Summer" does not show, as it stands under merged cells, A4:A5, ${MOVED}`]);
});

it("names what new merged cells hide", async () => {
  expect(await said(costs(ROWS, ...OLD, "B2:C2"), costs(ROWS, ...OLD))).toEqual([
    '- sheet "Costs": C2 "900" does not show, as it stands under merged cells, B2:C2, of which Excel shows the first cell alone. Unmerge it, or put what stands there elsewhere.',
  ]);
});

it("says nothing where the merged cells moved with their rows, or hid the same before", async () => {
  const more = ROWS.toSpliced(3, 0, ["", "Ladders", 75]);
  expect(await said(costs(more, "A2:A3", "A4:A6", "A7:A8"), costs(ROWS, ...OLD))).toEqual([]);
  expect(await said(costs(ROWS, "A2:C2"), costs(ROWS, "A2:C2"))).toEqual([]);
});
