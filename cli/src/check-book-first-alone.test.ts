// ao check on formulas that come to a list and that the file holds for one cell alone, which shows its first value then.
import { afterEach, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

/** Sheet "Pressings": what each orchard sent in, and more cells put where they are named. */
function book(...cells: readonly (readonly [row: number, col: number, XCell])[]): string {
  const s = new XSheet("Pressings");
  s.cols.push({ min: 1, max: 9, width: 16 });
  s.line(1, 1, [{ v: "Orchard" }, { v: "Fruit" }, { v: "Crates" }]);
  for (const [k, row] of ([["Upper", "Quince", 12], ["Lower", "Damson", 9], ["Upper", "Bullace", 7], ["Upper", "Sloe", 3]] as const).entries()) s.line(k + 2, 1, row.map((v) => ({ v })));
  for (const [row, col, c] of cells) s.put(row, col, c);
  return bookFile("Pressings.xlsx", [s]);
}
const over = (f: string, ref: string): XCell => ({ f, v: "Upper", store: { kind: "array", ref, dynamic: false } });
const UNIQUE = "_xlfn.UNIQUE(A2:A5)";
const UPPER = '_xlfn._xlws.FILTER(B2:B5,A2:A5="Upper")';

async function said(now: string, ...old: string[]): Promise<string[]> {
  const { text } = await runAo(["check", now, ...old.flatMap((o) => ["--against", o])], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("comes to a list"));
}

it("names a list that shows its first value alone, plain or as an array formula of one cell", async () => {
  const heads = [[1, 5, { v: "Orchards" }], [1, 6, { v: "From Upper" }], [1, 7, { v: "In order" }]] as const;
  const lists = (): string => book(...heads, [2, 5, { f: UNIQUE, v: "Upper" }], [2, 6, { f: `IFERROR(${UPPER},"none")`, v: "Quince" }], [2, 7, over("_xlfn._xlws.SORT(B2:B5)", "G2")]);
  expect(await said(lists(), book(...heads))).toEqual([
    '- sheet "Pressings", E2 to G2: `=_xlfn.UNIQUE(A2:A5)` in E2 comes to a list, and Excel shows the first value of it alone, as the file holds it for that one cell; the others too. Enter each as an array formula over all the cells that the list fills (openpyxl: ws["E2"] = ArrayFormula("E2:...", "=..."), and the others so).',
  ]);
  expect(await said(lists(), lists())).toEqual([]);
});

it("says nothing of a list that has its cells, of one counted or joined, or of a filter that looks one value up", async () => {
  const look = (row: number): XCell => ({ f: `_xlfn._xlws.FILTER(C2:C5,B2:B5=E${row})`, v: 9 });
  expect(await said(book([2, 5, over(UNIQUE, "E2:E3")], [2, 7, { f: UNIQUE, v: "Upper", store: { kind: "array", ref: "G2:G3", dynamic: true } }]))).toEqual([]);
  expect(await said(book([2, 5, { f: `COUNTA(${UNIQUE})`, v: 2 }], [2, 6, { f: `_xlfn.TEXTJOIN(", ",TRUE,${UPPER})`, v: "Quince" }]))).toEqual([]);
  expect(await said(book([2, 5, { v: "Damson" }], [2, 6, look(2)], [3, 5, { v: "Sloe" }], [3, 6, look(3)], [7, 5, { v: "Quince" }], [7, 6, look(7)]))).toEqual([]);
});
