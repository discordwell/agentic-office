// A sheet the file had keeps its print set-up as the person left it: where filling a few of its cells leaves it
// printing its rows across pages, the save says so and gives the form to write if the person wants it on paper,
// and does not tell the agent to set it without asking, which changed a form's set-up against its request.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Pledges", a form: a label column A 12 wide, then twelve quarters 14 wide, over eight rows, no set-up. */
function pledges(): string {
  const s = new XSheet("Pledges");
  s.cols.push({ min: 1, max: 1, width: 12 }, { min: 2, max: 13, width: 14 });
  s.line(1, 1, [{ v: "Pledge" }, ...Array.from({ length: 12 }, (_, k) => ({ v: `Quarter ${k + 1}` }))]);
  for (let r = 2; r <= 9; r++) s.line(r, 1, [{ v: `Line ${r - 1}` }]);
  return written("Endowment.xlsx", writeXlsx({ title: "Endowment", sheets: [s], names: [], date1904: false }));
}

it("says how the form prints and the form to write, and does not tell the agent to set it", async () => {
  const file = pledges();
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const path = join(`${file}.ao`, "sheets", "Pledges.md");
  const filled = ["B2: 400", "C2: 400", "B3: 250", "C3: 250"];
  writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${filled.join("\n")}\n`);
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit).toBe(0);
  const line = saved.text.split("\n").find((l) => l.includes("Pledges prints its rows across")) ?? "";
  expect({
    offered: line.includes("and only the first shows column A; if the person wants it on paper, ` · "),
    told: line.includes("without asking"),
  }).toEqual({ offered: true, told: false });
});

it("says where a sheet prints on two pages across and where on one", async () => {
  // 89 characters of columns: 7.4 inches in Excel on a Mac, 6.5 in Excel on Windows, on a page with room for 7.1.
  const s = new XSheet("Notes");
  [9, 14, 6, 60].forEach((width, k) => s.cols.push({ min: k + 1, max: k + 1, width }));
  s.line(1, 1, [{ v: "Entry" }, { v: "Month" }, { v: "By" }, { v: "What changed" }]);
  for (let r = 2; r <= 6; r++) s.line(r, 1, [{ v: `n${r - 1}` }, { v: "May" }, { v: "TB" }, { v: `Slip ${r} tarred` }]);
  const file = written("Slips.xlsx", writeXlsx({ title: "Slips", sheets: [s], names: [], date1904: false }));
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const path = join(`${file}.ao`, "sheets", "Notes.md");
  writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\nA7: n6\nD7: Slip 7 tarred\n`);
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit).toBe(0);
  expect(saved.text).toContain("Notes prints its rows across 2 pages in Excel on a Mac, on one in Excel on Windows, and only the first shows column A;");
});
