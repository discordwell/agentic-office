// A list typed beside another's rows, a sort, and a line typed in the numbers the folder shows while the same save puts a row in.
import { afterEach, expect, test } from "vitest";
import { made, rows } from "../../../calls/src/testing/sheets.ts";
import { removeCopies } from "../testing/files.ts";
import { saved, type Edits, type Saved } from "../testing/receipt.ts";

afterEach(removeCopies);
const LOG = made({ Log: [["Boat", "Hours", "Fee"], ...rows(2, 6, (r) => [`Boat ${9 - r}`, r * 10, r])], Sum: [["First", { f: "Log!B2", v: 20 }], ["All", { f: "SUM(Log!B2:B6)", v: 200 }]] }, (s) => {
  s.chart = { title: "Hours", from: [6, 1], to: [12, 12], series: [{ name: "Log!$B$1", cat: "Log!$A$2:$A$4", val: "Log!$B$2:$B$4" }], cache: [{ cat: ["a", "b", "c"], val: [20, 30, 40] }], fill: "4472C4" };
  s.conditional.push({ sqref: "B3:B4", formula: "B3>25", dxf: "alert" });
});
const typed = (...lines: string[]): Edits => ({ "sheets/Log.md": (l) => [...l, ...lines] });
const cells = (r: Saved, ...at: string[]): unknown[] => at.map((a) => r.held(a));

test("a list typed under a heading of its own columns goes beside the rows that stand there, and leaves them as they were", async () => {
  const r = await saved(LOG, typed("## E2:F4: a row a line · header row 2", "2 | Crew | Days", "3 | Ann | 4", "4 | Bea | 5"));
  expect([r.exit, cells(r, "E2", "F2", "E3", "F3", "E4", "F4"), cells(r, "A2", "B2", "C2", "A4")]).toEqual([0, ["Crew", "Days", "Ann", 4, "Bea", 5], ["Boat 7", 20, 2, "Boat 5"]]);
});

test("a list whose heading names a column another line writes is refused whole, and no cell of either is changed", async () => {
  const lines = ["## C2:D4: a row a line", "2 | Crew | Days", "3 | Ann | 4", "4 | Bea | 5"];
  const r = await saved(LOG, typed(...lines));
  expect([r.exit, r.under("Not written, to fix:").length, cells(r, "C2", "C3", "D2", "D3"), r.lines("sheets/Log.md").slice(-4)]).toEqual([1, 1, [2, 3, null, null], lines]);
});

test("a sort says what still reads the rows by their old numbers: a formula elsewhere, a chart and a rule on some of them", async () => {
  const r = await saved(LOG, typed("sort by Boat"));
  expect([cells(r, "A2", "B2", "A6", "B6"), r.model.sheets[1]?.cells.get(1, 2)?.cached]).toEqual([["Boat 3", 60, "Boat 7", 20], expect.objectContaining({ n: 60 })]);
  const said = r.under("Rows sorted, once every other line was written:").join("\n");
  for (const fact of [/Sum!B1 =Log!B2 .*=Log!B6/u, /chart 1 .*rows 2 to 4/u, /B3>25 on B3:B4 stays on those cells/u]) expect(said).toMatch(fact);
});

test("a formula is read by the numbers the folder shows where the same save puts a row in, and saved by those it leaves", async () => {
  const r = await saved(LOG, typed("insert 1 row after 3", "4 | New | 7 | 8", "E1: =B4*2", "E5: =SUM(B2:B4)"));
  expect([r.exit, cells(r, "A4", "E1", "E6"), r.result("E1"), r.result("E6")]).toEqual([0, ["New", "=B5*2", "=SUM(B2:B5)"], 80, 97]);
});
