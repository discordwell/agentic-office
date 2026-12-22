// A function of a number that has no answer, or one too large to hold, is an error to the functions around it, as in
// Excel: IFERROR gives its second value and IF gives the error, where the calculator reckoned on with it.
import { afterEach, expect, it } from "vitest";
import { removeCopies } from "./testing/files.ts";
import { typedFormulas } from "./testing/typed-formulas.ts";

afterEach(removeCopies);

const CASES: readonly (readonly [string, string | number])[] = [
  ["IFERROR(ACOS(A1),0)*6371", 0],
  ["IFERROR(ASIN(-A1),-90)", -90],
  ['IF(ISERROR(EXP(A2)),"too large","fits")', "too large"],
  ['IF(EXP(A2)>1,"more","less")', "#NUM!"],
  ['IFERROR(FACT(A3),"too large")', "too large"],
  ["IFERROR(1/(1+EXP(A2)),-1)", -1],
  ["SUMPRODUCT(IFERROR(ACOS(A1:A3-1),0)*0+1)", 3],
  ["EXP(0)+FACT(5)+ACOS(1)", 121],
  ["-EXP(0)^2", 1],
  ['ACOS("x")', "#VALUE!"],
];

it("takes a function with no answer for the error it is in Excel", async () => {
  const { values } = await typedFormulas(["A1: 1.0000001", "A2: 1000", "A3: 200"], CASES.map(([f]) => f));
  expect(CASES.map(([f], i) => [f, values[i]])).toEqual(CASES);
});
