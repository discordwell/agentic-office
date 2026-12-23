// A person cut out of a Word chart, or given another name in it, whose row still stands in the chart's own workbook:
// ao check names it with the cells to change, and says nothing where the workbook was changed with the chart.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { chartWord } from "./testing/word-chart.ts";

afterEach(removeCopies);

const [MAUD, OWEN, PETRA] = [["Maud Quillfern", 14], ["Owen Trask", 3], ["Petra Sandoe", 2]] as const;
const ALL = [MAUD, OWEN, PETRA];
const old = (): string => chartWord("Days.docx", ALL, ALL);
async function said(now: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old()], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it("names the rows a chart no longer draws and its workbook holds, with the call that empties them", async () => {
  const lines = await said(chartWord("Now.docx", [OWEN, PETRA], ALL, 3));
  expect(lines).toEqual([expect.stringContaining('its own workbook still holds "Maud Quillfern"')]);
  expect(lines[0]).toContain('for r in ("A2:B2",)');
});

it("names a person who has another name in the chart alone, with the cell to write", async () => {
  const lines = await said(chartWord("Now.docx", [["Person A", 14], OWEN, PETRA], ALL));
  expect(lines).toEqual([expect.stringContaining('`wb["Sheet1"]["A2"] = "Person A"`')]);
});

it("says nothing where the workbook was changed with the chart", async () => {
  expect(await said(chartWord("Now.docx", [OWEN, PETRA], [OWEN, PETRA]))).toEqual([]);
});
