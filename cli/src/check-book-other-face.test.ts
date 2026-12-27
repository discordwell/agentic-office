// ao check on cells that a script put into a workbook with no look of their own: they show in Calibri, the workbook's
// default, where whoever made it set another typeface on every cell.
import { afterEach, describe, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const OWN = { font: { name: "Arial", size: 10 } };
const row = (values: readonly (string | number)[], s: NonNullable<XCell["s"]> | null): XCell[] => values.map((v) => (s === null ? { v } : { v, s }));
type Put = readonly (readonly [at: number, col: number, values: readonly (string | number)[], look: NonNullable<XCell["s"]> | null])[];
/** Sheet "Fees", every cell in Arial 10, with what `more` puts on it. */
function fees(more: Put = [], own: NonNullable<XCell["s"]> | null = OWN): XSheet {
  const s = new XSheet("Fees");
  s.cols.push({ min: 1, max: 8, width: 22 });
  s.line(1, 1, row(["Berth", "Boat", "Fee"], own));
  ["Teal", "Wren", "Plover", "Dunlin", "Avocet"].forEach((boat, k) => s.line(k + 2, 1, row([`B${k + 1}`, boat, 140 + k * 5], own)));
  for (const [at, col, values, look] of more) s.line(at, col, row(values, look));
  return s;
}
/** Sheet "Feed", a longer list made of it. */
function feed(look: NonNullable<XCell["s"]> | null): XSheet {
  const s = new XSheet("Feed");
  s.cols.push({ min: 1, max: 2, width: 22 });
  s.line(1, 1, row(["Boat", "Fee"], look));
  ["Teal", "Wren", "Plover", "Dunlin", "Avocet"].forEach((boat, k) => s.line(k + 2, 1, row([boat, 140 + k * 5], look)));
  return s;
}
async function faces(now: readonly XSheet[], was: readonly XSheet[]): Promise<string[]> {
  const { text } = await runAo(["check", bookFile("Moorings.xlsx", [...now]), "--against", bookFile("Moorings.xlsx", [...was])], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("Calibri"));
}
const BLOCK: Put = [[12, 5, ["Scenario", "Income"], null], [13, 5, ["All let", 725], null], [14, 5, ["One empty", 565], null], [15, 5, ["Two empty", 420], null]];
const SET = 'Set Arial on them, and size 10 where they are 11 (openpyxl: f = copy(cell.font); f.name = "Arial"; cell.font = f).';

describe("ao check on new cells in a workbook's default typeface", () => {
  it("names a new sheet where the workbook is in another, and a block put on an old one", async () => {
    expect(await faces([fees(), feed(null)], [fees()])).toEqual([
      `- sheet "Feed": its cells are in Calibri, the default of a cell with no look of its own, where the workbook is in Arial. ${SET}`,
    ]);
    expect(await faces([fees(BLOCK)], [fees()])).toEqual([
      `- sheet "Fees", E12 to F15: these cells are in Calibri, the default of a cell with no look of its own, where the rest of the sheet is in Arial. ${SET}`,
    ]);
    expect(await faces([fees(BLOCK), feed(null)], [fees()])).toEqual([expect.stringContaining("is in Arial, and the same on one more sheet. Set Arial")]);
  });

  it("says nothing of a note or two, of a workbook that had such cells, or of a sheet with a look of its own", async () => {
    expect(await faces([fees(BLOCK.slice(0, 2))], [fees()])).toEqual([]);
    const mixed = fees([[9, 1, ["Fees are due by the third of the month."], null]]);
    expect(await faces([mixed, feed(null)], [mixed])).toEqual([]);
    expect(await faces([fees(), feed({ font: { name: "Calibri", size: 11, bold: true }, fill: "DDEEDD" })], [fees()])).toEqual([]);
    expect(await faces([fees(), feed(OWN)], [fees()])).toEqual([]);
  });

  it("says nothing of a workbook that was set in the default as a whole, with or without a new sheet", async () => {
    const whole = fees([], { font: { name: "Calibri", size: 11 } });
    expect(await faces([whole], [fees()])).toEqual([]);
    expect(await faces([whole, feed(null)], [fees()])).toEqual([]);
  });

  it("names a sheet that a program wrote anew, without the look that its cells had", async () => {
    expect(await faces([fees([], null)], [fees()])).toEqual([
      `- sheet "Fees", A1 to C6: these cells are in Calibri, the default of a cell with no look of its own, where the sheet was in Arial. ${SET}`,
    ]);
  });

  it("leaves new rows of a list to the line that says so", async () => {
    const rows: Put = [[7, 1, ["B6", "Knot", 165], null], [8, 1, ["B7", "Smew", 170], null], [9, 1, ["B8", "Eider", 175], null]];
    expect(await faces([fees(rows)], [fees()])).toEqual([expect.stringMatching(/new in the list and not in the look of its other rows: .*are in Calibri 11, not Arial 10/u)]);
  });
});
