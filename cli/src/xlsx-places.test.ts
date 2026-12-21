// The place INDEX or OFFSET gives, typed new: its row and column, a range that ends there, an OFFSET that starts there
// and a range to sum given by it are worked out as Excel does.
import { afterEach, expect, it } from "vitest";
import { removeCopies } from "./testing/files.ts";
import { typedFormulas } from "./testing/typed-formulas.ts";

afterEach(removeCopies);

const CELLS = [
  "A1: plot",
  "B1: trees",
  "C1: posts",
  "A2: north",
  "B2: 1",
  "C2: 100",
  "A3: south",
  "B3: 2",
  "C3: 200",
  "A4: north",
  "B4: 4",
  "C4: 400",
  "A5: west",
  "B5: 8",
  "C5: 800",
  "D1: 3",
];

const CASES: readonly (readonly [string, number | string])[] = [
  ['ROW(INDEX(A2:A5,MATCH("south",A2:A5,0)))', 3],
  ["ROW(INDEX(B2:C5,D1,2))", 4],
  ['COLUMN(INDEX(A1:C1,MATCH("posts",A1:C1,0)))', 3],
  ["ROW(INDEX(B2:B5,9))", "#REF!"],
  ["SUM(B2:INDEX(B2:B5,D1))", 7],
  ["SUM(INDEX(B:B,2):INDEX(B:B,D1))", 3],
  ["COUNTA(A2:INDEX(A:A,D1+1))", 3],
  ["SUM(INDEX(B2:C5,4,2):B4)", 1212],
  ["SUM(B2:OFFSET(B6,-1,0))", 15],
  ["SUM(OFFSET(B2,D1,0):B3)", 14],
  ["OFFSET(INDEX(B2:B5,2),1,1)", 400],
  ['SUMIF(A2:A5,"north",INDEX(B2:C5,1,2))', 500],
  ['SUMIF(A2:A5,"north",OFFSET(A2,0,1))', 5],
  ["SHEET(A1)", 1],
];

it("gives each formula of a place its value", async () => {
  const { values } = await typedFormulas(CELLS, CASES.map(([f]) => f));
  expect(CASES.map(([f], i) => [f, values[i]])).toEqual(CASES);
});

it("leaves a range that ends at what CHOOSE gives for Excel, and says what to write", async () => {
  const { values, receipt } = await typedFormulas(CELLS, ["SUM(B2:CHOOSE(D1,B3,B4,B5))"]);
  expect(values).toEqual([null]);
  expect(receipt).toContain("write its end by INDEX or OFFSET, as B2:INDEX(B2:B99,E1)");
});
