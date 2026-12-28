// Ranges a formula reckons with, typed new. Inside SUMPRODUCT a function of one value takes each of several, a row's
// number or a place; in a plain formula Excel takes one cell of the range, so such a line is written as an array formula.
import { afterEach, expect, it } from "vitest";
import { removeCopies } from "./testing/files.ts";
import { typedFormulas } from "./testing/typed-formulas.ts";

afterEach(removeCopies);

const CELLS = [
  "A1: kind",
  "B1: litres",
  "A2: rye",
  "B2: 1",
  "A3: oat",
  "B3: 2",
  "A4: rye",
  "B4: 4",
  "A5: spelt",
  "B5: 8",
  "D1: 407",
  "D2: -3",
  "D3: 5",
];

const CASES: readonly (readonly [string, number | string])[] = [
  ["SUMPRODUCT((MOD(ROW(B2:B5),2)=0)*B2:B5)", 5],
  ["SUMPRODUCT(MID(D1,ROW(A1:A3),1)*1)", 11],
  ["SUMPRODUCT(LARGE(B2:B5,ROW(A1:A2)))", 12],
  ['SUMPRODUCT(SUBTOTAL(9,OFFSET(B2,ROW(B2:B5)-ROW(B2),0))*(A2:A5="rye"))', 5],
  ["SUMPRODUCT((MOD(ROW(B2:B5)-ROW(B2),3)=0)*1)", 2],
  ['INDEX(B2:B5,MATCH(1,INDEX((A2:A5="rye")*(B2:B5>1),0),0))', 4],
];

it("inside SUMPRODUCT each value is taken", async () => {
  const { values } = await typedFormulas(CELLS, CASES.map(([f]) => f));
  expect(CASES.map(([f], i) => [f, values[i]])).toEqual(CASES);
});

it("CHOOSE by several places there is left for Excel", async () => {
  const { values, receipt } = await typedFormulas(CELLS, ["SUMPRODUCT(CHOOSE({1,2},B2:B5,B2:B5))"]);
  expect(values).toEqual([null]);
  expect(receipt).toContain("a list in braces giving several ranges side by side: name the cells themselves");
});

it("inside SUM each value is taken too, and one a row outside it is not written", async () => {
  const formulas = ['SUM((A2:A5="rye")*B2:B5)', "SUM(B2:B5)*2", "B2:B5*2"];
  const { values, receipt } = await typedFormulas(CELLS, formulas, 1);
  expect(values).toEqual([5, 30, null]);
  expect(receipt).toContain("one a row is `E3:E6: =B2*2`, and one value of them all =SUM(B2:B5*2)");
});
