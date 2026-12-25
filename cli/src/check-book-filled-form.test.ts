// ao check on a workbook in which a figure was put into an empty cell of a list, without the number format that the
// others of its column have.
import { afterEach, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const CODE = "#,##0.00";
const PIECES = ["Winch", "Cleat", "Shackle", "Fairlead", "Tarpaulin", "Davit", "Capstan", "Grapnel"];
const PRICES = [1200, 14.5, 9.75, null, 340.5, 2400.5, 90, 75];
/** Sheet "Rigging": a line a piece with what it cost, its fourth one `fourth`; `last` under them all. */
function book(fourth: XCell | null, code = CODE, last: XCell | null = null): string {
  const s = new XSheet("Rigging");
  s.cols.push({ min: 1, max: 2, width: 18 });
  s.line(1, 1, [{ v: "Piece" }, { v: "Cost" }]);
  for (const [k, name] of PIECES.entries()) s.line(k + 2, 1, [{ v: name }, k === 3 ? fourth : { v: PRICES[k] ?? 0, s: { numFmt: code } }]);
  s.line(PIECES.length + 2, 1, [{ v: "Pieces bought" }, last]);
  return bookFile("Rigging.xlsx", [s]);
}

async function findings(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it("names a figure put into an empty cell that shows otherwise than its column", async () => {
  expect(await findings(book({ v: 385.2 }), book(null))).toEqual([
    '- sheet "Rigging", B5: a figure put into an empty cell without the number format of the others in its column: B5 shows "385.2" and would show "385.20" with it. Give it its column\'s format, `#,##0.00`.',
  ]);
});

it("says nothing where it shows the same, has the format, stands under the list, or stood there before", async () => {
  expect(await findings(book({ v: 385 }, "#,##0"), book(null, "#,##0"))).toEqual([]);
  expect(await findings(book({ v: 385.2, s: { numFmt: CODE } }), book(null))).toEqual([]);
  expect(await findings(book(null, CODE, { v: 7 }), book(null))).toEqual([]);
  expect(await findings(book({ v: 385.2 }), book({ v: 385.2 }))).toEqual([]);
});
