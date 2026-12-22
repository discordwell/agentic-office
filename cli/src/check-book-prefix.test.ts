// ao check on a workbook a program wrote: a newer function under the name a person types, which Excel shows as #NAME?,
// named with its cells and the formula as the file has to hold it; and nothing for one written so.
import { afterEach, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

async function findings(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

/** Sheet "Pressings": four fruits with how many were pressed, and in column D the formulas given, from row 2. */
function pressings(...formulas: readonly string[]): XSheet {
  const s = new XSheet("Pressings");
  s.line(1, 1, [{ v: "Fruit" }, { v: "Pressed" }]);
  for (const [k, name] of ["Quince", "Damson", "Bullace", "Sloe"].entries()) s.line(k + 2, 1, [{ v: name }, { v: 40 + 7 * k }]);
  for (const [k, f] of formulas.entries()) s.put(k + 2, 4, { f, v: 47 });
  return s;
}
const book = (...formulas: readonly string[]): string => bookFile("Pressings.xlsx", [pressings(...formulas)]);

const ONE = '- sheet "Pressings", D2: Excel shows #NAME?, as XLOOKUP stands in the file without the prefix that Excel knows it by there. Write it in the file with its prefix, as =_xlfn.XLOOKUP("Damson",A2:A5,B2:B5).';

it("names a newer function written without its prefix, with the old file known and not", async () => {
  const now = book('XLOOKUP("Damson",A2:A5,B2:B5)');
  expect(await findings(now)).toEqual([ONE]);
  expect(await findings(now, book())).toEqual([ONE]);
});

it("says several in one line, with where they stand and the first as it is to be written", async () => {
  const f = (row: number): string => `IFS(B${row}>50,"much",TRUE,TEXTJOIN(" ",TRUE,A${row},B${row}))`;
  expect(await findings(book(f(2), f(3), f(4)))).toEqual([
    '- sheet "Pressings", D2 to D4: Excel shows #NAME?, as IFS and TEXTJOIN stand in the file without the prefix that Excel knows them by there. Write each in the file with its prefix, the first as =_xlfn.IFS(B2>50,"much",TRUE,_xlfn.TEXTJOIN(" ",TRUE,A2,B2)).',
  ]);
});

it("says of one that fills several cells that it is an array formula over them", async () => {
  expect((await findings(book("SORT(A2:A5)")))[0]).toMatch(/as =_xlfn\._xlws\.SORT\(A2:A5\), an array formula over all the cells it fills\.$/u);
});

it("says nothing of a function under its prefix, of an old one, or of one the old file holds so too", async () => {
  expect(await findings(book('_xlfn.XLOOKUP("Damson",A2:A5,B2:B5)', "NETWORKDAYS.INTL(B2,B5)", "SUMIFS(B2:B5,A2:A5,A3)"))).toEqual([]);
  const was = book('XLOOKUP("Damson",A2:A5,B2:B5)');
  expect(await findings(book('XLOOKUP("Damson",A2:A5,B2:B5)', "SUM(B2:B5)"), was)).toEqual([]);
});

it("says nothing of a function the workbook defines under that name", async () => {
  const names = [{ name: "CONCAT", formula: "Pressings!$A$2" }];
  const file = written("Pressings.xlsx", writeXlsx({ title: "Pressings", sheets: [pressings("CONCAT(A2,A3)")], names, date1904: false }));
  expect(await findings(file)).toEqual([]);
});
