// ao check on a sheet that a script made as the copy of another, without the colour rule and the panes of that one.
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const LINES = ["Rent", "Heat", "Rope", "Paint", "Fees", "Wages", "Fuel", "Post", "Tools"];
/** A plan of a cost a row; `bare` without its rule and panes. */
function plan(name: string, { bare = false, lines = LINES } = {}): XSheet {
  const s = new XSheet(name);
  s.cols.push({ min: 1, max: 3, width: 14 });
  s.line(1, 1, [{ v: "Cost" }, { v: "June" }, { v: "July" }]);
  for (const [k, l] of lines.entries()) s.line(k + 2, 1, [{ v: l }, { v: 100 + k }, { v: 90 + 2 * k }]);
  if (!bare) {
    s.freeze = { rows: 1, cols: 1 };
    s.conditional.push({ sqref: "B2:C10", formula: "B2>105", dxf: "alert" });
  }
  return s;
}
/** All that is said of a workbook with `put` beside the sheets it had. */
async function said(had: readonly XSheet[], ...put: readonly XSheet[]): Promise<string[]> {
  const { text } = await runAo(["check", bookFile("Quay.xlsx", [...had, ...put]), "--against", bookFile("Quay, as it was.xlsx", had)], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
async function lines(...put: readonly XSheet[]): Promise<string[]> {
  const { text } = await runAo(["check", bookFile("Quay.xlsx", [plan("Costs"), ...put]), "--against", bookFile("Quay, as it was.xlsx", [plan("Costs")])], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("cop"));
}

it("names what copies of a sheet lack that it has, in one line where they lack the same", async () => {
  expect(await lines(plan("Costs low", { bare: true }), plan("Costs high", { bare: true }))).toEqual([
    '- sheets "Costs low" and "Costs high": made as copies of "Costs", and what that one has is missing there: the colour rule on B2:C10 and the panes that stay in view (B2). Set those on each copy too (openpyxl: conditional_formatting.add and freeze_panes = "B2"), as copy_worksheet leaves them behind.',
  ]);
});

it("says nothing of a whole copy, or of a sheet with lines of its own", async () => {
  expect(await lines(plan("Costs low"))).toEqual([]);
  expect(await lines(plan("Berths", { bare: true, lines: LINES.map((l) => `${l} at the quay`) }))).toEqual([]);
});

it("says nothing of what the copy has from the sheet it was made of, and names what it alone shows wrong", async () => {
  const costs = (name: string, ...more: readonly string[]): XSheet => {
    const s = plan(name);
    s.line(12, 1, [{ v: "Rope for the long pier and for both boats" }, { v: 40 }, { v: 45 }]);
    for (const [k, text] of more.entries()) s.line(13 + k, 1, [{ v: text }, { v: 50 }, { v: 55 }]);
    return s;
  };
  expect(await said([plan("Costs")], costs("Costs high"))).toEqual([expect.stringContaining('sheet "Costs high", A12: shows its text cut off by the next cell')]);
  expect(await said([costs("Costs")], costs("Costs high"))).toEqual([]);
  expect(await said([costs("Costs")], costs("Costs high", "Paint for the sheds behind the old quay"))).toEqual([expect.stringMatching(/^- sheet "Costs high", A13: shows its text cut off by the next cell/u)]);
});
