// ao check on merged cells of a workbook that a script took apart to write into them and never merged again.
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const [TITLE, SPRING, SUMMER, NOTE] = ["A1:E1", "B2:C2", "D2:E2", "B6:E7"];
const ALL = [TITLE, SPRING, SUMMER, NOTE];
interface Said {
  readonly title?: string;
  readonly spring?: string;
  /** What stands beside "Spring", under the merged cell that says it. */
  readonly beside?: string;
  readonly extra?: number;
}
/** Sheet "Dues": a title over the table, two seasons over two columns each, and a note over two rows. */
function dues(merges: readonly string[], { title = "Quay dues for 2026", spring = "Spring", beside, extra = 0 }: Said = {}): string {
  const s = new XSheet("Dues");
  s.cols.push({ min: 1, max: 5, width: 14 });
  s.line(1, 1, [{ v: title }]);
  s.line(2, 1, [{}, { v: spring }, beside === undefined ? {} : { v: beside }, { v: "Summer" }, {}]);
  s.line(3, 1, ["Boat", "Berths", "Due", "Berths", "Due"].map((v) => ({ v })));
  s.line(4, 1, ["Skiff", 12, 150, 14, 180].map((v) => ({ v })));
  if (extra > 0) s.line(5, 1, ["Punt", 3, 90, 3, 95].map((v) => ({ v })));
  s.line(5 + extra, 1, ["Barge", 2, 900, 2, 950].map((v) => ({ v })));
  s.line(6 + extra, 1, [{ v: "Note" }, { v: "Paid in April" }]);
  s.merges.push(...merges);
  return bookFile("Dues.xlsx", [s]);
}
async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("merge"));
}

it("names one merged cell that came apart, and several of a sheet in one line", async () => {
  expect(await said(dues([SPRING, SUMMER, NOTE], { title: "Quay dues for 2027" }), dues(ALL))).toEqual([
    '- sheet "Dues": A1:E1 was one merged cell and is none now: "Quay dues for 2027" stands in its first cell alone. Merge it again, unless it was to come apart (openpyxl: ws.merge_cells("A1:E1")).',
  ]);
  expect(await said(dues([]), dues(ALL))).toEqual([
    '- sheet "Dues": 4 merged cells are none now, and what they say stands in their first cells alone: A1:E1 "Quay dues for 2026", B2:C2 "Spring", D2:E2 "Summer" and 1 more. Merge them again, unless they were to come apart (openpyxl: ws.merge_cells("A1:E1")).',
  ]);
});

it("finds it where its rows moved", async () => {
  expect(await said(dues([TITLE, SPRING, SUMMER], { extra: 1 }), dues(ALL))).toEqual([expect.stringContaining('B7:E8 was one merged cell and is none now: "Paid in April"')]);
});

it("says nothing where the cells it covered were filled, where it was merged otherwise, or where it moved along", async () => {
  expect(await said(dues([TITLE, SUMMER, NOTE], { spring: "Early", beside: "Late" }), dues(ALL))).toEqual([]);
  expect(await said(dues(["A1:C1", SPRING, SUMMER, NOTE]), dues(ALL))).toEqual([]);
  expect(await said(dues([TITLE, SPRING, SUMMER, "B7:E8"], { extra: 1 }), dues(ALL))).toEqual([]);
});
