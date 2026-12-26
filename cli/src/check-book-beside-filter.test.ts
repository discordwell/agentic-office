// ao check names the columns right beside a list that a change filtered, or that it put beside a table, and that the
// arrows do not take in: a sort by them moves the other columns and leaves these where they are.
import { afterEach, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const BOATS = [["Tern", 4], ["Alder", 9], ["Heron", 2], ["Kelpie", 7], ["Osprey", 5]] as const;

/** Sheet "Boats", two columns of five boats under a filter on `filter`, with `more` in the columns after them. */
function boats(filter: string | null, more: readonly (readonly [string, (row: number) => XCell | null])[] = [], table?: string): string {
  const s = new XSheet("Boats");
  s.line(1, 1, [{ v: "Boat" }, { v: "Days out" }, ...more.map(([v]) => ({ v }))]);
  BOATS.forEach(([v, days], k) => s.line(k + 2, 1, [{ v }, { v: days }, ...more.map(([, of]) => of(k + 2) ?? { v: "" })]));
  s.autoFilter = filter;
  if (table !== undefined) s.tables.push({ name: "Fleet", ref: table, totals: false, columns: [{ name: "Boat" }, { name: "Days out" }] });
  return bookFile("Boats.xlsx", [s]);
}
async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ") && l.includes("arrows"));
}
const berth = ["Berth", (row: number): XCell => ({ v: `Q${row}` })] as const;
const due = ["Due", (row: number): XCell => ({ f: `B${row}*35`, v: 35 * (BOATS[row - 2]?.[1] ?? 0) })] as const;

it("names typed columns beside a filter, and beside a table", async () => {
  expect(await said(boats("A1:B6", [berth, ["Skipper", () => ({ v: "Ines Ode" })]]), boats(null))).toEqual([
    '- sheet "Boats", C1:D6: the filter ends at column B, before "Berth" and "Skipper": a sort by its arrows moves the columns up to B and leaves those where they are, beside other rows. Set the filter on A1:D6 (openpyxl: sheet.auto_filter.ref = "A1:D6").',
  ]);
  expect(await said(boats(null, [berth], "A1:B6"), boats(null, [], "A1:B6"))).toEqual([
    '- sheet "Boats", C1:C6: the table "Fleet" ends at column B, before "Berth": a sort by its arrows moves the columns up to B and leaves that one where it is, beside other rows. Make the table A1:C6, with a column for each of its headings.',
  ]);
});

it("names a column of formulas where some rows have none, and not where each has one, as they follow their row", async () => {
  const some = ["Due", (row: number) => (row === 4 ? null : due[1](row))] as const;
  expect(await said(boats("A1:B6", [some]), boats(null))).toEqual([expect.stringContaining('before "Due"')]);
  expect(await said(boats("A1:B6", [due]), boats(null))).toEqual([]);
});

it("says nothing of a filter that takes them in, of columns that stood there before, or of a note beside the list", async () => {
  expect(await said(boats("A1:C6", [berth]), boats(null))).toEqual([]);
  expect(await said(boats(null, [["Berths", berth[1]]], "A1:B6"), boats(null, [berth], "A1:B6"))).toEqual([]);
  expect(await said(boats("A1:B6", [["Note", (row) => (row === 2 ? { v: "Out until May" } : null)]]), boats(null))).toEqual([]);
});

it("leaves a filter that was there before the change to the line on the sheet's settings, which is said once", async () => {
  const { text } = await runAo(["check", boats("A1:B6", [berth]), "--against", boats("A1:B6")], { PATH: "" });
  expect(text.split("\n").filter((l) => l.includes("filter"))).toEqual([expect.stringContaining("its filter still ends at column B")]);
});
