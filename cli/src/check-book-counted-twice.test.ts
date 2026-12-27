// ao check on a total whose range holds the total of some of its own rows, which adds their figures twice, and on an
// average, a middle, a largest value or a count that takes a total for one figure more.
import { afterEach, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

/** Sheet "Jars": two kinds with a total each, by the formulas given for row 4 and row 8, in columns B and C. */
function jars(first: string, last: string): string {
  const s = new XSheet("Jars");
  s.cols.push({ min: 1, max: 1, width: 14 });
  const both = (f: string, v: number): XCell[] => ["B", "C"].map((c) => ({ f: f.replaceAll("#", c), v }));
  s.line(1, 1, [{ v: "Kind" }, { v: "Sold" }, { v: "Kept" }]);
  s.line(2, 1, [{ v: "Damson" }, { v: 4 }, { v: 4 }]);
  s.line(3, 1, [{ v: "Quince" }, { v: 5 }, { v: 5 }]);
  s.line(4, 1, [{ v: "Dark" }, ...both(first, 9)]);
  s.line(5, 1, [{ v: "Medlar" }, { v: 6 }, { v: 6 }]);
  s.line(6, 1, [{ v: "All" }, ...both(last, 24)]);
  return bookFile("Jars.xlsx", [s]);
}
const check = async (now: string, ...old: string[]): Promise<string[]> =>
  (await runAo(["check", now, ...old.flatMap((o) => ["--against", o])], { PATH: "" })).text.split("\n").filter((l) => l.includes("twice"));

it("names a total over rows and the total of some of them", async () => {
  const said = (f: string): string => `- sheet "Jars", B6 to C6: \`=${f}\` counts B4 too, which is itself the sum of B2:B3: those figures are in it twice. Add up the rows or their totals, not both.`;
  expect(await check(jars("SUM(#2:#3)", "SUM(#2:#5)"))).toEqual([said("SUM(B2:B5)")]);
  expect(await check(jars("SUBTOTAL(9,#2:#3)", "SUM(#2:#5)"))).toEqual([said("SUM(B2:B5)")]);
});

it("says nothing where the subtotals leave each other out, the rows are added up beside them, or it stood so", async () => {
  expect(await check(jars("SUBTOTAL(9,#2:#3)", "SUBTOTAL(9,#2:#5)"))).toEqual([]);
  expect(await check(jars("SUM(#2:#3)", "SUM(#4:#5)"))).toEqual([]);
  expect(await check(jars("SUM(#2:#3)", "SUM(#2:#5)/2"))).toEqual([]);
  expect(await check(jars("SUM(#2:#3)", "SUM(#2:#5)"), jars("SUM(#2:#3)", "SUM(#2:#5)"))).toEqual([]);
});

it("names an average, a largest value and a count that take the total under a list for one of its figures", async () => {
  const run = async (f: string): Promise<string[]> => (await runAo(["check", jars("SUM(#2:#3)", f)], { PATH: "" })).text.split("\n").filter((l) => l.startsWith("- "));
  const said = (f: string): string => `- sheet "Jars", B6 to C6: \`=${f}(B2:B4)\` takes B4 for one of the figures, which is the sum of B2:B3. Leave the total out of its range.`;
  for (const f of ["AVERAGE", "MAX", "COUNT"]) expect(await run(`${f}(#2:#4)`)).toEqual([said(f)]);
  // The smallest is another figure, and one over the rows alone is right.
  expect(await run("MIN(#2:#4)")).toEqual([]);
  expect(await run("AVERAGE(#2:#3)")).toEqual([]);
});

it("names a sum that a formula goes on with, over rows and their total", async () => {
  const over = (f: string): Promise<string[]> => check(jars("SUM(#2:#3)", f), jars("SUM(#2:#3)", "SUM(#4:#5)"));
  expect(await over("SUM(#2:#5)*1.2")).toEqual(["- sheet \"Jars\", B6 to C6: `=SUM(B2:B5)*1.2` counts B4 too, which is itself the sum of B2:B3: those figures are in it twice. Add up the rows or their totals, not both."]);
  for (const f of ["SUM(#2:#5)/2", "SUM(#2:#5)*0.5", "SUM(#2:#5)-#4", "SUM(#4:#5)*1.2"]) expect(await over(f), f).toEqual([]);
});
