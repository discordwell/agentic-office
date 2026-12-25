// ao check on numbers of many digits in cells of no format of their own, which Excel shows in powers of ten, and on
// those with more digits than a number holds there.
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

/** Sheet "Jars": a jar a row and the number under its bars, in this format and a column this wide. */
function jars(numbers: readonly (number | string)[], { numFmt, width }: { numFmt?: string; width?: number } = {}): string {
  const s = new XSheet("Jars");
  s.line(1, 1, [{ v: "Jar" }, { v: "Under its bars" }]);
  for (const [k, v] of numbers.entries()) s.line(k + 2, 1, [{ v: `Jar ${k + 1}` }, { v, ...(numFmt === undefined ? {} : { s: { numFmt } }) }]);
  if (width !== undefined) s.cols.push({ min: 2, max: 2, width });
  return bookFile("Jars.xlsx", [s]);
}
const check = async (now: string, ...old: string[]): Promise<string[]> =>
  (await runAo(["check", now, ...old.flatMap((o) => ["--against", o])], { PATH: "" })).text.split("\n").filter((l) => l.startsWith("- ") && /powers of ten|keeps 15/u.test(l));

const BARS = [5012345678900, 5012345678917, 5012345678924];

it("names numbers of twelve digits and more that no format of their own writes in full, and what does", async () => {
  expect(await check(jars(BARS, { width: 20 }))).toEqual([
    '- sheet "Jars", B2 to B4: they hold numbers of 13 digits, which Excel shows in powers of ten, "5.0E+12", in cells without a number format, however wide the column is. Give them the number format `0`, or `#,##0` where they are amounts.',
  ]);
  expect(await check(jars(BARS, { width: 20, numFmt: "0" }))).toEqual([]);
  expect(await check(jars(BARS.map(String), { width: 20 }))).toEqual([]);
  expect(await check(jars([50123456789, 501234567], { width: 20 }))).toEqual([]);
});

it("names shorter ones whose column is too narrow for their digits, with the width that shows them", async () => {
  expect(await check(jars([7012345678, 7012345679], { width: 8 }))).toEqual([
    '- sheet "Jars", B2 to B3: they hold numbers of 10 digits, for which column B is too narrow: Excel shows them in powers of ten, "7.0E+09". Give them the number format `0`, or `#,##0` where they are amounts, and column B a width of 12.',
  ]);
  expect(await check(jars([7012345678, 7012345679], { width: 12 }))).toEqual([]);
  expect(await check(jars([7012345678, ...BARS], { width: 8 }))).toEqual([
    expect.stringContaining("B3 to B5: they hold numbers of 13 digits, which Excel shows in powers of ten"),
    expect.stringContaining("B2: it holds a number of 10 digits, for which column B is too narrow: Excel shows it in powers of ten"),
  ]);
});

it("names numbers of more digits than Excel keeps, whatever their format is", async () => {
  expect(await check(jars([8944500100200300, 8944500100200317, 8944500100200324], { width: 24, numFmt: "0" }))).toEqual([
    '- sheet "Jars", B3 to B4: they hold numbers of 16 digits, and Excel keeps 15 of a number: the last reads 0 there. Write them as text (openpyxl: a string), from where they came from.',
  ]);
});

it("says nothing of those that the file showed so before", async () => {
  const before = jars(BARS, { width: 20 });
  expect(await check(jars([...BARS, 5012345678931], { width: 20 }), before)).toEqual([]);
});
