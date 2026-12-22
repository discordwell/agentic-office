// ao check on a cell that does not do as the formulas of its column do.
import { afterEach, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

/** Sheet "Trays": from row 2 on, 14 rows of trays, plants a tray and their product, and where one is put another cell. */
function book(put: Readonly<Record<number, XCell>> = {}, more: (s: XSheet) => void = () => undefined): string {
  const s = new XSheet("Trays");
  s.line(1, 1, [{ v: "Trays" }, { v: "Plants a tray" }, { v: "Plants" }]);
  for (let r = 2; r < 16; r++) s.line(r, 1, [{ v: r }, { v: 40 }, put[r] ?? { v: r * 40, f: `A${r}*B${r}` }]);
  more(s);
  return bookFile("Trays.xlsx", [s]);
}
/** What ao check says of column C. */
const said = async (now: string, ...old: string[]): Promise<string[]> =>
  (await runAo(["check", now, ...old.flatMap((o) => ["--against", o])], { PATH: "" })).text.split("\n").filter((l) => /^- sheet "Trays", C\d/u.test(l));
const reads = (row: number): XCell => ({ v: row * 40, f: `A${row}*B${row}` });

it("names a formula off its row, one that reads other cells and a typed number where the column makes it sure", async () => {
  const lines = await said(book({ 5: reads(4), 8: { v: 350 }, 11: { v: 121, f: "A11*A11" } }));
  expect(lines).toHaveLength(3);
  expect(lines.find((l) => l.includes("C5"))).toContain("reads the row above its own, `=A4*B4`, where the 11 others like it in the column read their own. Make it `=A5*B5`");
  expect(lines.find((l) => l.includes("C8"))).toContain("a typed number stands among 11 formulas like `=A8*B8`");
  expect(lines.find((l) => l.includes("C11"))).toContain("reads other cells, `=A11*A11`, than the 11 others like it in the column. Make it `=A11*B11`");
});

it("names all the formulas that a change left a row off, and none that stood so before", async () => {
  const off = (): string => book(Object.fromEntries([6, 7, 8, 9, 10, 11, 12, 13, 14, 15].map((r) => [r, reads(r - 1)])));
  const lines = await said(off(), book());
  expect(lines).toHaveLength(1);
  expect(lines[0]).toContain("C6 to C15: their formulas read the row above their own, C6 `=A5*B5`, where they read their own before. Make C6 `=A6*B6` and the others likewise");
  expect(await said(off(), off())).toEqual([]);
});

it.each<[string, () => string]>([
  ["a number typed for a row that has no figure to reckon with", () => book({ 8: { v: 350 } }, (s) => s.put(8, 1, { v: "about 9" }))],
  ["a number in a colour of its own", () => book({ 8: { v: 350, s: { font: { color: "0000FF" } } } })],
  ["a formula with another figure typed in it", () => book({ 8: { v: 160, f: "A8*B8/2" } })],
  ["a total that adds up its column as the ones beside it do", () => book({ 8: { v: 9, f: "SUM(C2:C7)" } }, (s) => s.put(8, 2, { v: 9, f: "SUM(B2:B7)" }))],
  ["a list of days in which some start anew", () => book({}, (s) => { for (let r = 2; r < 16; r++) s.put(r, 3, r % 6 === 2 ? { v: r } : { v: 1, f: `C${r - 1}` }); })],
])("says nothing of %s", async (_, made) => {
  expect(await said(made())).toEqual([]);
});
