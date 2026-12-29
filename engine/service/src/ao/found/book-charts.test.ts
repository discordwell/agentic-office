// A chart of a workbook that draws nothing, or a series of it that does, is named with the reason, and one that may still come to a figure is not.
import { expect, test } from "vitest";
import { made, type Rows } from "../../../../../calls/src/testing/sheets.ts";
import { emptyCharts } from "./book-charts.ts";

const FEES: Rows = [["Boat", "Fee", "Later"], ["Gig", 5], ["Punt", 3]];
/** What is said of the chart of columns B and C over these rows. */
const drawn = (rows: Rows, vals: readonly string[] = ["Log!$B$2:$B$3"], hidden = false): string[] =>
  emptyCharts(made({ Log: rows }, (s) => {
    if (hidden) s.hiddenRows.add(2).add(3);
    s.chart = { title: "Fees", from: [5, 1], to: [9, 12], series: vals.map((val, k) => ({ name: `Log!$${"BC"[k] ?? "B"}$1`, cat: "Log!$A$2:$A$3", val })), cache: vals.map(() => ({ cat: ["Gig", "Punt"], val: [5, 3] })), fill: "4472C4" };
  }));

test("a chart that draws nothing is named with why: its cells empty, words, hidden or gone", () => {
  expect(drawn(FEES)).toEqual([]);
  for (const [why, lines] of [
    [/is empty/u, drawn(FEES.map((r) => r.slice(0, 1)))],
    [/holds words, not numbers \("5 t"\)/u, drawn([["Boat", "Fee"], ["Gig", "5 t"], ["Punt", "3 t"]])],
    [/hidden rows/u, drawn(FEES, undefined, true)],
    [/no longer there/u, drawn(FEES, ["#REF!"])],
  ] as const) expect(lines).toEqual([expect.stringMatching(new RegExp(`chart 1 "Fees": it draws nothing: .*${why.source}`, "u"))]);
});

test("a series that reads words is named beside those that draw, and an empty one or a formula with no value stored is not", () => {
  const both = ["Log!$B$2:$B$3", "Log!$C$2:$C$3"];
  expect(drawn([["Boat", "Fee", "Later"], ["Gig", 5, "none"], ["Punt", 3, "none"]], both)).toEqual([expect.stringMatching(/chart 1 "Fees": series 2 draws nothing: Log!C2:C3 holds words/u)]);
  expect(drawn(FEES, both)).toEqual([]);
  expect(drawn([["Boat", "Fee"], ["Gig", { f: "2+3" }], ["Punt", { f: "1+2" }]])).toEqual([]);
});
