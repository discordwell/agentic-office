// ao check on formulas that read a table's column by a name that no column of it has any more.
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

/** Sheet "Stalls" with the table Takings, a stall a row, and sheet "In all" with formulas that read its columns. */
function book(columns: readonly string[], formulas: readonly string[]): string {
  const s = new XSheet("Stalls");
  s.cols.push({ min: 1, max: 4, width: 14 });
  s.line(1, 1, columns.map((v) => ({ v })));
  ["Honey", "Bread", "Cheese"].forEach((v, k) => s.line(k + 2, 1, [{ v }, ...columns.slice(1).map((_, c) => ({ v: 40 + 7 * k + c }))]));
  s.tables.push({ name: "Takings", ref: `A1:${"ABCD"[columns.length - 1] ?? "A"}4`, totals: false, columns: columns.map((name) => ({ name })) });
  const all = new XSheet("In all");
  formulas.forEach((f, k) => all.line(k + 1, 1, [{ f }]));
  return bookFile("Stalls.xlsx", [s, all]);
}
async function findings(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ") && l.includes("Takings["));
}

const FORMULAS = ["SUM(Takings[Amount])", "SUM(Takings[Fee])", "SUM(Takings[[Amount]:[Fee]])"];

it("names the formulas that read a column by the name it had, with the one it has now", async () => {
  const old = book(["Stall", "Amount", "Fee"], FORMULAS);
  expect(await findings(book(["Stall", "Paid in", "Fee"], FORMULAS), old)).toEqual([
    '- sheet "In all", A1 and A3: their formulas read Takings[Amount], and that column is "Paid in" now. Write Takings[Paid in] in them.',
  ]);
  expect(await findings(book(["Stall", "Paid in", "Fee"], ["SUM(Takings[Paid in])"]), old)).toEqual([]);
  expect(await findings(book(["Stall", "amount", "Fee"], FORMULAS), old)).toEqual([]);
});

it("names the columns that the table has where one was taken out, or where no old file is known", async () => {
  const now = book(["Stall", "Fee"], ["SUM(Takings[Amount])"]);
  const line = '- sheet "In all", A1: its formula reads Takings[Amount], and the table has no such column ("Stall" and "Fee"). Name in it the column that is meant.';
  expect(await findings(now, book(["Stall", "Amount", "Fee"], ["SUM(Takings[Amount])"]))).toEqual([line]);
  expect(await findings(now)).toEqual([line]);
  expect(await findings(now, book(["Stall", "Fee"], ["SUM(Takings[Amount])", "1+1"]))).toEqual([]);
});
