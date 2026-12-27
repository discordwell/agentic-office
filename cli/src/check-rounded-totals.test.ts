// ao check on totals and differences that miss their figures by no more than the rounding of what is shown or given.
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

type Cell = string | number;
const book = (rows: readonly (readonly Cell[])[], numFmt = "General"): string => {
  const s = new XSheet("Quay");
  rows.forEach((r, k) => s.line(k + 1, 1, r.map((v) => (typeof v === "number" ? { v, s: { numFmt } } : { v }))));
  return bookFile("Quay.xlsx", [s]);
};
async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const heat = (...loads: readonly number[]): readonly (readonly Cell[])[] => [["Heat", "Loads"], ...loads.map((n, k) => [["Wood", "Gas", "Oil", "Total"][k] ?? "", n])];
it("says nothing of a total that misses what its cells show by their rounding, and names one that misses it by more", async () => {
  const old = book(heat(13.1, 30.3, 1.2, 44.6), "0.0");
  // 13.04, 30.44 and 1.34 show 13.0, 30.4 and 1.3, which make 44.7, and come to 44.82.
  expect(await said(book(heat(13.04, 30.44, 1.34, 44.82), "0.0"), old)).toEqual([]);
  expect(await said(book(heat(13.04, 30.44, 1.34, 45.32), "0.0"), old)).toEqual([expect.stringContaining('"45.3" was the sum of the rows')]);
});

it("says nothing of figures given anew that were rounded before they were written", async () => {
  const parts = (...loads: readonly (readonly [number, number, number])[]): string => book([["Loads by quay", "May", "June"], ...["Both quays", "East quay", "West quay"].map((quay, k) => [quay, ...loads.map((l) => l[k] ?? 0)])], "0.00");
  const old = parts([26.41, 18.12, 8.29], [15.44, 9.31, 6.13]);
  expect(await said(parts([27.04, 18.55, 8.5], [16.04, 9.83, 6.21]), old)).toEqual([]);
  expect(await said(parts([27.04, 18.55, 8.29], [16.04, 9.83, 6.21]), old)).toEqual([expect.stringContaining("27.04 less 18.55 makes 8.49")]);
});
