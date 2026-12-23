// ao check on percents typed as whole numbers into cells that show a percent.
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

/** Sheet "Rates": a kind of ticket a row from row 2, with its discount in a percent format. */
function book(rates: readonly number[]): string {
  const s = new XSheet("Rates");
  s.cols.push({ min: 1, max: 2, width: 16 });
  s.line(1, 1, [{ v: "Ticket" }, { v: "Discount" }]);
  rates.forEach((v, k) => s.line(k + 2, 1, [{ v: `Ticket ${String.fromCharCode(65 + k)}` }, { v, s: { numFmt: "0%" } }]));
  return bookFile("Rates.xlsx", [s]);
}
const said = async (now: string, ...old: string[]): Promise<string[]> =>
  (await runAo(["check", now, ...old.flatMap((o) => ["--against", o])], { PATH: "" })).text.split("\n").filter((l) => l.startsWith("- "));
const OLD = [0.05, 0.1, 0.2, 0.25];

it("names percents typed as whole numbers, with what they show and what to write", async () => {
  expect(await said(book([5, 10, 20, 12.5]), book(OLD))).toEqual([
    '- sheet "Rates", B2 to B5: they hold percents typed as whole numbers: 5 in a percent format shows as "500%". Write each as its share of 1, 0.05 for 5%.',
  ]);
  expect(await said(book([0.05, 0.1, 15, 0.25]), book(OLD))).toEqual([
    '- sheet "Rates", B4: it holds a percent typed as a whole number: 15 in a percent format shows as "1500%". Write it as its share of 1, 0.15 for 15%.',
  ]);
});

it("says nothing of growth past 100%, nor of what the old workbook held", async () => {
  expect(await said(book([1.2, 2.35, 5.4, 0.8]), book(OLD))).toEqual([]);
  expect(await said(book([5, 10, 20, 12.5, 0.1]), book([5, 10, 20, 12.5]))).toEqual([]);
});
