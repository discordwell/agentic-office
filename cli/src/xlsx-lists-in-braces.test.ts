// A list in braces typed into a formula, as OR(ISNUMBER(SEARCH({"a","b"},A2))) or SUM(LARGE(B2:B7,{1,2,3})): each item
// is worked out, as Excel does in a function that takes a list. In a cell by itself Excel shows the first item's answer.
import { afterEach, describe, expect, it } from "vitest";
import { removeCopies } from "./testing/files.ts";
import { typedFormulas } from "./testing/typed-formulas.ts";

afterEach(removeCopies);

const CELLS = [
  "A1: herb",
  "B1: stems",
  "C1: weeks",
  "A2: yarrow",
  "B2: 3",
  "C2: 2",
  "A3: teasel",
  "B3: 10",
  "C3: 4",
  "A4: yarrow",
  "B4: 25",
  "C4: 6",
  "A5: burdock",
  "B5: 7",
  "C5: 9",
];

const CASES: readonly (readonly [string, number | string | boolean])[] = [
  ['OR(ISNUMBER(SEARCH({"zz","row"},A2)))', true],
  ['IF(OR(ISNUMBER(SEARCH({"zz","qq"},A2))),"yes","no")', "no"],
  ['COUNT(FIND({"o","w","z"},A2))', 2],
  ["SUM(LARGE(B2:B5,{1,2,3}))", 42],
  ["AVERAGE(SMALL(B2:B5,{1,2}))", 5],
  ['SUM(COUNTIFS(A2:A5,{"yarrow","teasel"},B2:B5,">5"))', 2],
  ['SUM(SUMIFS(B2:B5,A2:A5,{"yarrow","burdock"}))', 35],
  ['SUMPRODUCT((A2:A5={"yarrow","burdock"})*B2:B5)', 35],
  ['SUM(VLOOKUP("teasel",A2:C5,{2,3},FALSE))', 14],
  ['SUM(COUNTIFS(A2:A5,{"yarrow","teasel"},B2:B5,{">5";"<5"}))', 3],
  ["SUM(ROUND({1.4,2.6},0))", 4],
  ['TEXTJOIN("+",TRUE,COUNTIF(A2:A5,{"yarrow","teasel"}))', "2+1"],
  ["NPV(0.25,{5,25})", 20],
];

describe("a list in braces", () => {
  it("is worked out item by item in a function that takes a list", async () => {
    const { values } = await typedFormulas(CELLS, CASES.map(([f]) => f));
    expect(CASES.map(([f], i) => [f, values[i]])).toEqual(CASES);
  });

  it("whose answers no function takes is left for Excel, and the receipt says to put one around it", async () => {
    const { values, receipt } = await typedFormulas(CELLS, [
      'IF(ISNUMBER(SEARCH({"zz","row"},A2)),1,0)',
      "SUM(LINEST({1,2,4},{2,3,9}))",
    ]);
    expect(values).toEqual([null, null]);
    expect(receipt).toContain("SEARCH with a list in braces, of which Excel shows the first item's answer alone");
    expect(receipt).toContain("LINEST of a list in braces: put the numbers in cells and name them");
  });
});
