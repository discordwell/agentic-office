// Dates Excel counts before March 1900, an empty cell's day 0 of January among them, typed new; days off counted by
// WORKDAY; and functions of two lists over one with a gap.
import { afterEach, describe, expect, it } from "vitest";
import { removeCopies } from "./testing/files.ts";
import { typedFormulas } from "./testing/typed-formulas.ts";

afterEach(removeCopies);

/** Monday 4 May 2026 in A1, days off below; A9 stays empty. */
const CELLS = [
  "A1: 2026-05-04",
  "A2: 2026-05-06",
  "A3: 2026-05-07",
  "A4: 60",
  "A5: 31",
  "A6: 61",
  "A7: due",
  "B1: 3",
  "B2: 5",
  "B4: 9",
  "C1: 2",
  "C2: 1",
  "C3: 8",
  "C4: 6",
];

const CASES: readonly (readonly [string, number | string])[] = [
  ["YEAR(A9)", 1900],
  ["MONTH(A9)", 1],
  ["DAY(A9)", 0],
  ["WEEKDAY(A9)", 7],
  ['IF(MONTH(A9)=1,"January","later")', "January"],
  ["MONTH(A4)*100+DAY(A4)", 229],
  ["DAY(A5)", 31],
  ["MONTH(A6)*100+DAY(A6)", 301],
  ["YEAR(A1)", 2026],
  ["MONTH(A7)", "#VALUE!"],
  ["WORKDAY(A1,3,A2:A3)", 46153],
  ["WORKDAY(A1,-1,A2:A3)", 46143],
  ["WORKDAY.INTL(A1,1,1,A2:A3)", 46147],
  ["EDATE(A1,1)", 46177],
  ["DATE(YEAR(A9),MONTH(A9),1)", 1],
  ["DATE(YEAR(A9),MONTH(A9)+1,0)", 31],
  ["DATE(YEAR(A4),3,0)", 60],
  ["DATE(YEAR(A4),3,1)", 61],
  ["DATE(YEAR(A1),MONTH(A1)+1,0)", 46173],
  ["COVARIANCE.P(B1:B2,C1:C2)", -0.5],
];

describe("days", () => {
  it("before March 1900, and days off, are worked out as Excel counts them", async () => {
    const { values } = await typedFormulas(CELLS, CASES.map(([f]) => f));
    expect(CASES.map(([f], i) => [f, values[i]])).toEqual(CASES);
  });

  it("counted from an empty cell are left for Excel, and the receipt writes the guard", async () => {
    const formulas = ["EDATE(A9,1)", 'DATEDIF(A9,A1,"y")', 'IF(A9="","",EOMONTH(A9,0))', "E1+1"];
    const { values, receipt } = await typedFormulas(CELLS, formulas);
    expect(values).toEqual([null, null, "", null]);
    expect(receipt).toContain('write =IF(A2="","",EDATE(…)) for a row not filled in yet');
  });
});

it("two lists one of which has a gap are left for Excel", async () => {
  const { values, receipt } = await typedFormulas(CELLS, ["COVARIANCE.S(B1:B4,C1:C4)", "SUMX2PY2(B1:B4,C1:C4)"]);
  expect(values).toEqual([null, null]);
  expect(receipt).toContain("name only the rows that hold two numbers");
});
