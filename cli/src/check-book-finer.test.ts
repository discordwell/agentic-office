// ao check on a sentence of a workbook that gives a cell's figure with more decimals than the cell shows.
import { afterEach, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const ONE = { numFmt: "0.0" } as const;

/** Sheet "Yield": the kilns' losses in percent, shown with one decimal, and under them a sentence on the two in all. */
function book(mean: number, median: number, sentence: string, more: readonly XCell[] = []): string {
  const s = new XSheet("Yield");
  s.cols.push({ min: 1, max: 1, width: 60 }, { min: 2, max: 4, width: 14 });
  s.line(1, 1, [{ v: "Measure" }, { v: "This year" }]);
  s.line(2, 1, [{ v: "Mean loss in the firing (%)" }, { f: "AVERAGE(B7:B9)", v: mean, s: ONE }]);
  s.line(3, 1, [{ v: "Median loss in the firing (%)" }, { f: "MEDIAN(B7:B9)", v: median, s: ONE }]);
  if (more.length > 0) s.line(4, 1, [...more]);
  s.line(12, 1, [{ v: sentence }]);
  return bookFile("Yield.xlsx", [s]);
}
async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("still says"));
}

it("names a sentence that gives a cell's old figure with more decimals than the cell shows", async () => {
  const sentence = "Reckoned a second time by hand, the mean loss comes to 12.64% of the bricks.";
  expect(await said(book(12.7197, 12.1754, sentence), book(12.6379, 12.1754, sentence))).toEqual([
    '- Yield!A12 ("…the mean loss comes to 12.64% of the bricks."): it still says "12.64%", where Yield!B2 now says "12.72%". Write "12.72%" there, unless it means another figure.',
  ]);
});

it("says nothing where the words speak of something else, or another row holds the figure still", async () => {
  const other = "The lorry weighs 12.64% more than the scales at the gate allow.";
  expect(await said(book(12.7197, 12.1754, other), book(12.6379, 12.1754, other))).toEqual([]);
  const sentence = "Reckoned a second time by hand, the mean loss comes to 12.64% of the bricks.";
  const last: XCell[] = [{ v: "Mean loss of the year before (%)" }, { v: 12.6379, s: ONE }];
  expect(await said(book(12.7197, 12.1754, sentence, last), book(12.6379, 12.1754, sentence, last))).toEqual([]);
});
