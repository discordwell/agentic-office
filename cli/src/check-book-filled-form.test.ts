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

/** Sheet "Loft": a line a piece with its length and price; its cost, length times price, in the first `had` rows, and in the rest as `rest` gives it. */
function loft(had: number, rest: (row: number, cost: number) => XCell | null): string {
  const s = new XSheet("Loft");
  s.cols.push({ min: 1, max: 4, width: 18 });
  s.line(1, 1, [{ v: "Piece" }, { v: "Length" }, { v: "Price" }, { v: "Cost" }]);
  for (const [k, name] of PIECES.entries()) {
    const [row, length, price] = [k + 2, 2.25 + k, 3.7 + k * 1.1];
    s.line(row, 1, [{ v: name }, { v: length }, { v: price }, k < had ? { f: `B${row}*C${row}`, v: length * price, s: { numFmt: CODE } } : rest(row, length * price)]);
  }
  return bookFile("Loft.xlsx", [s]);
}

it("names formulas filled down without the format of the ones above them", async () => {
  const old = loft(4, () => null);
  const fix = "Give each the format of row 5 in its column (openpyxl: sheet.cell(r, c).number_format = sheet.cell(5, c).number_format).";
  expect(await findings(loft(4, (r, v) => ({ f: `B${r}*C${r}`, v })), old)).toEqual([
    `- sheet "Loft", D6 to D9: formulas filled down without the number format of the same ones above them: D6 shows "50.625" and would show "50.63" with it. ${fix}`,
  ]);
  expect((await findings(loft(4, (r) => ({ f: `B${r}*C${r}` })), old)).join("\n")).toContain(
    `- sheet "Loft", D6 to D9: formulas filled down without the number format of the same ones above them: D5 has \`${CODE}\` and D6 none. ${fix}`,
  );
});

it("says nothing of formulas filled down with the format, or of another formula", async () => {
  const old = loft(4, () => null);
  expect(await findings(loft(4, (r, v) => ({ f: `B${r}*C${r}`, v, s: { numFmt: CODE } })), old)).toEqual([]);
  expect((await findings(loft(4, (r, v) => ({ f: `C${r}*2`, v })), old)).join("\n")).not.toContain("filled down");
});
