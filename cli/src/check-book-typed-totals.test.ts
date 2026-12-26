// ao check on a sheet put into a workbook whose totals are typed numbers under the rows they add up.
import { afterEach, expect, it } from "vitest";
import { isTold } from "@agentic-office/service/ao/check";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

/** Sheet `name`: what four boats brought in, crates and pounds, with `total` in the row under them. */
function catches(name: string, ...total: XCell[]): XSheet {
  const s = new XSheet(name);
  s.line(1, 1, [{ v: "Boat" }, { v: "Crates" }, { v: "Pounds" }]);
  [["Curlew", 14, 120.5], ["Dunlin", 9, 80.25], ["Teal", 21, 199.1], ["Eider", 6, 44.15]].forEach(([boat = "", crates = 0, pounds = 0], i) => s.line(i + 2, 1, [{ v: boat }, { v: crates }, { v: pounds }]));
  if (total.length > 0) s.line(6, 1, total);
  return s;
}
const log = (): XSheet => catches("Log");
async function lines(now: readonly XSheet[], old: readonly XSheet[]): Promise<string[]> {
  const { text } = await runAo(["check", bookFile("Boats.xlsx", [...now]), "--against", bookFile("Boats, as they were.xlsx", [...old])], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("typed number"));
}
const TOTAL = { v: "Total" };

it("names the typed totals of a new sheet, with the formula for the first", async () => {
  expect(await lines([log(), catches("March", TOTAL, { v: 50 }, { v: 444 })], [log()])).toEqual([
    '- sheet "March", B6 to C6: the totals are typed numbers: they stay as they are when one of the rows above is corrected. Have formulas add them up, `=SUM(B2:B5)` in B6, then run ao check on it with --values, which stores what they come to.',
  ]);
  expect(await lines([log(), catches("March", TOTAL, { v: 50 }, { f: "SUM(C2:C5)", v: 444 })], [log()])).toEqual([
    '- sheet "March", B6: the total is a typed number: it stays as it is when one of the rows above is corrected. Have a formula add them up, `=SUM(B2:B5)` in B6, then run ao check on it with --values, which stores what it comes to.',
  ]);
});

it("names a typed total that an empty row parts from the rows it adds up", async () => {
  const apart = (total: number): XSheet => {
    const s = catches("March");
    s.line(7, 1, [TOTAL, { v: total }]);
    return s;
  };
  expect(await lines([log(), apart(50)], [log()])).toEqual([
    '- sheet "March", B7: the total is a typed number: it stays as it is when one of the rows above is corrected. Have a formula add them up, `=SUM(B2:B5)` in B7, then run ao check on it with --values, which stores what it comes to.',
  ]);
  expect(await lines([log(), apart(44)], [log()])).toEqual([]);
});

it("says nothing of a sheet that stood there, of a number that is no sum of its rows, or where the workbook's own totals are typed", async () => {
  const typed = [TOTAL, { v: 50 }, { v: 444 }];
  expect(await lines([catches("Log", ...typed)], [log()])).toEqual([]);
  expect(await lines([log(), catches("March", TOTAL, { v: 61 })], [log()])).toEqual([]);
  expect(await lines([log(), catches("March", { v: "Osprey" }, { v: 50 })], [log()])).toEqual([]);
  expect(await lines([catches("Log", ...typed), catches("March", ...typed)], [catches("Log", ...typed)])).toEqual([]);
});

it("is told already where the reply says that the figures are typed", () => {
  const key = "typed totals March";
  expect(isTold({ key }, "The sheet March holds plain numbers, no formulas.")).toBe(true);
  expect(isTold({ key }, "The sheet March adds up to 444.")).toBe(false);
});
