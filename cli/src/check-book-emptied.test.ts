// ao check on cells that held a formula and hold nothing now, while others still read them, and on a workbook that a
// program wrote from its values alone, where the file held none.
import { afterEach, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const FIELDS = ["North", "South", "Upper", "Lower"];
interface Book {
  /** Rows whose weight is left empty, and whether the total of the weights is there. */
  readonly without?: readonly number[];
  readonly total?: XCell;
  readonly bales?: (k: number) => XCell;
  readonly year?: XCell;
}
/** Sheet "Bales", each field's bales and what they weigh, and sheet "Year", which reads the total. */
function book({ without = [], total = { f: "SUM(C2:C5)", v: 41.5 }, bales = (k) => ({ v: 31 + 7 * k }), year = { f: "Bales!C6", v: 41.5 } }: Book = {}): string {
  const [s, y] = [new XSheet("Bales"), new XSheet("Year")];
  s.line(1, 1, [{ v: "Field" }, { v: "Bales" }, { v: "Tonnes" }]);
  for (const [k, field] of FIELDS.entries()) s.line(2 + k, 1, [{ v: field }, bales(k), ...(without.includes(2 + k) ? [] : [{ f: `B${2 + k}*0.25`, v: (31 + 7 * k) / 4 }])]);
  s.line(6, 1, [{ v: "Total" }, {}, total]);
  y.line(1, 1, [{ v: "Tonnes in the year" }, year]);
  return bookFile("Bales.xlsx", [s, y]);
}
async function said(now: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", book()], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ") && l.includes("empty,"));
}

it("names a formula that is gone from a cell which others still read", async () => {
  expect(await said(book({ total: {} }))).toEqual([
    '- sheet "Bales", C6: the formula `=SUM(C2:C5)` is gone and the cell is empty, while Year!B1 still reads it. Put it back, or say in your reply that it was to go.',
  ]);
  expect(await said(book({ without: [3, 4] }))).toEqual([
    '- sheet "Bales", C3:C4: 2 formulas like `=B3*0.25` are gone and the cells are empty, while C6 still reads them. Put them back, or say in your reply that they were to go.',
  ]);
});

it("names them all where the sheet holds no formula any more", async () => {
  expect(await said(book({ without: [2, 3, 4, 5], total: {}, year: { v: 41.5 } }))).toEqual([
    '- sheet "Bales", C2:C6: 5 formulas like `=B2*0.25` are gone and the cells are empty, and the sheet holds no formula any more. Put them back (what pandas writes, or openpyxl from a workbook loaded with data_only=True, has no formulas), or say in your reply that they were to go.',
  ]);
});

it("says nothing of one that nothing reads, or that went with the figures it reckoned with", async () => {
  expect(await said(book({ total: {}, year: { v: 41.5 } }))).toEqual([]);
  expect(await said(book({ without: [3], bales: (k) => (k === 1 ? {} : { v: 31 + 7 * k }) }))).toEqual([]);
});
