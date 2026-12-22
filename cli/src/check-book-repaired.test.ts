// ao check on a workbook another program wrote, for what Excel repairs or takes out as it opens it though every part
// reads well: a table with numbers for headings, or over a merge, another table or the sheet's own filter; validations
// that share cells or read what Excel lets none read; a formula written with semicolons; names no table or sheet takes.
import { afterEach, describe, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { copied, removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
type Change = (s: XSheet) => void;
const NAMES = [{ name: "Rate", formula: "Moorings!$C$2" }];

/** Sheet "Moorings": three buoys with their depth and fee under a header row, a table named Buoys, and choices in F. */
function moorings(change: Change = () => undefined, name = "Moorings"): XSheet {
  const s = new XSheet(name);
  s.cols.push({ min: 1, max: 6, width: 14 });
  s.line(1, 1, [{ v: "Buoy" }, { v: "Depth" }, { v: "Fee" }, null, null, { v: "Kinds" }]);
  for (const [k, buoy] of ["Red", "Green", "White"].entries()) s.line(k + 2, 1, [{ v: buoy }, { v: 4 + k }, { v: 30 + k }, null, null, { v: `Kind ${k + 1}` }]);
  s.tables.push({ name: "Buoys", ref: "A1:C4", totals: false, columns: [{ name: "Buoy" }, { name: "Depth" }, { name: "Fee" }] });
  change(s);
  return s;
}
const file = (sheets: readonly XSheet[], names = NAMES): string => written("Moorings.xlsx", writeXlsx({ title: "Moorings", sheets, names, date1904: false }));
const heading = (col: number, name: string, v: number): Change => (s) => {
  s.put(1, col, { v });
  const [table] = s.tables.splice(0);
  if (table !== undefined) s.tables.push({ ...table, columns: table.columns.map((c, k) => (k === col - 1 ? { name } : c)) });
};
const list = (sqref: string, formula1: string): Change => (s) => void s.validations.push({ sqref, type: "list", formula1 });

async function lines(...args: string[]): Promise<string[]> {
  const { text } = await runAo(["check", ...args], NO_RENDERER);
  return text.split("\n").filter((l) => l.startsWith("- "));
}

describe("ao check on what Excel repairs as it opens a workbook", () => {
  it.each<[string, Change, string]>([
    [
      "numbers for a table's headings",
      (s) => (heading(2, "2025", 2025)(s), heading(3, "2026", 2026)(s)),
      `- sheet "Moorings", B1 and C1: the table Buoys has numbers for headings there, and Excel takes out a table whose headings are not its columns' names as text. Write them as text: "2025" and "2026".`,
    ],
    [
      "a table over merged cells",
      (s) => s.merges.push("A3:B3"),
      `- sheet "Moorings", A1:C4: the table Buoys has merged cells in it, A3:B3, and Excel repairs the file over it. Unmerge them.`,
    ],
    [
      "a table over another",
      (s) => s.tables.push({ name: "Fees", ref: "C1:C4", totals: false, columns: [{ name: "Fee" }] }),
      `- sheet "Moorings", A1:C4: the tables Buoys and Fees share cells, and Excel repairs the file over it. Give each table cells of its own.`,
    ],
    [
      "the sheet's own filter over a table",
      (s) => (s.autoFilter = "A1:C4"),
      `- sheet "Moorings", A1:C4: the sheet's own filter on A1:C4 lies over the table Buoys, and Excel repairs the file over it. Take the sheet's filter off: the table has filter buttons of its own.`,
    ],
    [
      "two lists on the same cells",
      (s) => (list("D2:D9", "$F$2:$F$4")(s), list("D8:D20", "$F$2:$F$3")(s)),
      `- sheet "Moorings", D8:D9: two validations hold the same cells, and Excel may take every drop-down of the sheet out over it. Take these cells out of one of the two ranges.`,
    ],
    [
      "a list that reads two ranges",
      list("D2:D9", "$F$2:$F$3,$F$4"),
      `- sheet "Moorings", D2:D9: its validation reads two ranges joined by a comma, and Excel takes such a validation out. Give that formula a name in the workbook and let the validation read the name.`,
    ],
    [
      "a list whose range ends in a function",
      list("D2:D9", "$F$2:INDEX($F$2:$F$4,3)"),
      `- sheet "Moorings", D2:D9: its validation reads a range made of other than two plain cells, and Excel takes such a validation out. Give that formula a name in the workbook and let the validation read the name.`,
    ],
    [
      "choices typed past 255 characters",
      list("D2:D9", `"${Array.from({ length: 40 }, (_, k) => `Mooring ${k + 10}`).join(",")}"`),
      `- sheet "Moorings", D2:D9: its drop-down types out more than 255 characters of choices, and Excel takes such a list out. Write the choices in cells and let the list read those.`,
    ],
    [
      "formulas with semicolons",
      (s) => (s.put(2, 5, { f: "IF(B2>4;C2;0)", v: 0 }), s.put(3, 5, { f: "IF(B3>4;C3;0)", v: 31 })),
      `- sheet "Moorings", E2 and E3: a formula there parts its arguments with ;, \`=IF(B2>4;C2;0)\`, and Excel takes such a formula out. Write it with commas, as a file holds a formula in every language.`,
    ],
    [
      "a formula never closed",
      (s) => s.put(2, 5, { f: "SUM(C2:C4", v: 93 }),
      `- sheet "Moorings", E2: a formula there does not close what it opens, or closes more, \`=SUM(C2:C4\`, and Excel takes such a formula out. Write the whole formula.`,
    ],
    [
      "a table called as a cell",
      (s) => s.tables.push({ name: "Q1", ref: "F1:F4", totals: false, columns: [{ name: "Kinds" }] }),
      `- sheet "Moorings", F1:F4: the table "Q1" reads as a cell, and Excel repairs the file over it. Call it Q1_ or the like, in the formulas that name it too.`,
    ],
  ])("names %s, with the old file and without it, and once only", async (_, change, line) => {
    const [now, old] = [file([moorings(change)]), file([moorings()])];
    expect(await lines(now, "--against", old)).toContain(line);
    expect(await lines(now)).toContain(line);
    expect(await lines(now, "--against", copied(now, "was.xlsx"))).toEqual([]);
  });

  it("names a sheet's name that is too long and a name that holds a space", async () => {
    const long = "Moorings of the northern river wall";
    const now = file([moorings(), moorings((s) => void s.tables.splice(0), long)], [...NAMES, { name: "Day rate", formula: "Moorings!$C$3" }]);
    const found = await lines(now);
    expect(found).toContain(`- sheet "${long}": its name has 35 characters, and Excel takes 31, so it is renamed as the file opens. Give it another name, in the formulas that name it too.`);
    expect(found).toContain(`- the workbook's names: the name "Day rate" holds a space or starts with a digit, and Excel repairs the file over it. Call it Day_rate or the like, in the formulas that name it too.`);
  });

  it("says nothing of a table with a merge beside it and lists beside each other that Excel takes as they are", async () => {
    const now = file([
      moorings((s) => {
        s.merges.push("A6:C6");
        s.put(2, 5, { f: 'SUM(B2:B4,C2:C4)&";"', v: "108;" });
        for (const [k, formula] of ["$F$2:$F$4", "INDIRECT($A$2)", "OFFSET($F$2,0,0,COUNTA($F$2:$F$4),1)", '"Red;Green,White"', "Rate"].entries()) list(`${"GHIJK".charAt(k)}2:${"GHIJK".charAt(k)}9`, formula)(s);
        list("G10:G12 L2:L3", "$F$2:$F$4")(s);
      }),
    ]);
    expect(await lines(now, "--against", file([moorings()]))).toEqual([]);
  });
});
