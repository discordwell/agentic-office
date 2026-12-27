// ao check on the look of a total, or of a note under a list, that stays in the middle of it where rows were written
// over it and on below.
import { afterEach, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

type Style = NonNullable<XCell["s"]>;
const [BOLD, ITALIC]: [Style, Style] = [{ font: { bold: true } }, { font: { italic: true } }];
type Line = readonly [string, string | number | null, (Style | undefined)?];
const JOBS: readonly Line[] = [["Skiff", 40], ["Gig", 65], ["Punt", 30], ["Barge", 95]];
/** Sheet "Jobs": boats and what their refit costs, from row 2, each line in one look. */
function jobs(lines: readonly Line[]): string {
  const s = new XSheet("Jobs");
  s.cols.push({ min: 1, max: 2, width: 30 });
  s.line(1, 1, [{ v: "Boat", s: BOLD }, { v: "Refit", s: BOLD }]);
  lines.forEach(([boat, cost, look], k) => {
    s.put(k + 2, 1, { v: boat, ...(look === undefined ? {} : { s: look }) });
    if (cost !== null) s.put(k + 2, 2, { ...(typeof cost === "string" ? { f: cost, v: 0 } : { v: cost }), ...(look === undefined ? {} : { s: look }) });
  });
  return bookFile("Jobs.xlsx", [s]);
}
async function said(now: readonly Line[], old: readonly Line[]): Promise<string[]> {
  const { text } = await runAo(["check", jobs(now), "--against", jobs(old)], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("in the middle of the list"));
}

it("names the bold of a total that a new row was written over, and none where the row is plain", async () => {
  const old: Line[] = [...JOBS, ["Total", "SUM(B2:B5)", BOLD]];
  const grown = (look?: Style): Line[] => [...JOBS, ["Canoe", 25, look], ["Tender", 50], ["Total", "SUM(B2:B7)", BOLD]];
  expect(await said(grown(BOLD), old)).toEqual(['- sheet "Jobs", A6 to B6: show bold in the middle of the list, as the total that stood there did ("Total"). Give row 6 the look of row 5 (openpyxl: cell._style = copy(sheet.cell(5, cell.column)._style)).']);
  expect(await said([...JOBS, ["Canoe", 25, BOLD], ["Total", "SUM(B2:B6)", BOLD]], old)).toEqual([expect.stringContaining("A6 to B6: show bold in the middle of the list")]);
  expect(await said(grown(), old)).toEqual([]);
});

it("names the italics of a note, and none of a row that had its look before and moved down", async () => {
  const more: Line[] = [...JOBS, ["Canoe", 25, ITALIC], ["Tender", 50]];
  expect(await said(more, [...JOBS, ["Costs without the slip's fee", null, ITALIC]])).toEqual([expect.stringContaining('sheet "Jobs", A6: shows in italics in the middle of the list, as the note that stood there did ("Costs without the slip\'s fee")')]);
  const marked: Line[] = [["Skiff", 40], ["Gig", 65], ["Punt", 30], ["Barge", 95, BOLD], ["Total", "SUM(B2:B5)", BOLD], ["Lent out", 15]];
  expect(await said([["Canoe", 25], ...marked], marked)).toEqual([]);
});

it("says nothing of the line under the last row over a total, which moved down with its row", async () => {
  const lined = (...boats: readonly string[]): string => {
    const s = new XSheet("Jobs");
    s.cols.push({ min: 1, max: 2, width: 30 });
    s.line(1, 1, [{ v: "Boat", s: BOLD }, { v: "Refit", s: BOLD }]);
    boats.forEach((v, k) => s.line(k + 2, 1, [{ v }, { v: 40 + k, ...(k === boats.length - 1 ? { s: { border: "bottom" as const } } : {}) }]));
    s.line(boats.length + 2, 1, [{ v: "Total" }, { f: `SUM(B2:B${boats.length + 1})`, v: 0, s: { border: "bottom" } }]);
    s.line(boats.length + 3, 1, [{ v: "Per boat" }, { f: `B${boats.length + 2}/${boats.length}`, v: 0 }]);
    return bookFile("Jobs.xlsx", [s]);
  };
  const { text } = await runAo(["check", lined("Canoe", "Skiff", "Gig", "Punt", "Barge"), "--against", lined("Skiff", "Gig", "Punt", "Barge")], { PATH: "" });
  expect(text).not.toContain("in the middle of the list");
});
