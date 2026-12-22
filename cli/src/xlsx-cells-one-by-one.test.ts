// A function of one value handed the cells of a range inside SUMPRODUCT, typed new, as LEN(B2:B7) or SEARCH("a",B2:B7):
// Excel works it out for each cell, an empty one, a text and an error among them, and so does what a save stores. A few
// functions take no range there, and IF takes one only in an array formula: the receipt says what to write.
import { afterEach, describe, expect, it } from "vitest";
import { removeCopies } from "./testing/files.ts";
import { typedFormulas } from "./testing/typed-formulas.ts";

afterEach(removeCopies);

/** A2:A7 six herbs, one twice and one left out; B a list of beds; C numbers; D days; tiers in A10:B12. */
const CELLS = [
  "A1: herb",
  "B1: beds",
  "C1: stems",
  "D1: cut",
  "A2: yarrow",
  "B2: 1;2;",
  "C2: 3",
  "D2: 2026-03-02",
  "A3: teasel",
  "B3: 4;",
  "C3: 10",
  "D3: 2026-03-20",
  "A4: yarrow",
  "B4: 1;4;5;",
  "C4: 25",
  "D4: 2026-04-07",
  "B5: 2;",
  "C5: 7",
  "D5: 2026-04-08",
  "A6: burdock",
  "C6: 40",
  "D6: 2026-05-11",
  "A7: teasel",
  "B7: n/a",
  "C7: 5",
  "D7: 2026-05-30",
  "A10: 0",
  "B10: 0.5",
  "A11: 10",
  "B11: 0.25",
  "A12: 30",
  "B12: 0.1",
];

const CASES: readonly (readonly [string, number])[] = [
  ['SUMPRODUCT(LEN(B2:B7)-LEN(SUBSTITUTE(B2:B7,";","")))', 7],
  ['SUMPRODUCT((RIGHT(A2:A7,3)<>"row")*C2:C7)', 62],
  ['SUMPRODUCT((LEFT(A2:A7,1)="y")*C2:C7)', 28],
  ['SUMPRODUCT(ISERROR(SEARCH("ASEL",A2:A7))*C2:C7)', 75],
  ['SUMPRODUCT(--ISNUMBER(SEARCH({"row","burd"},A2:A7)))', 3],
  ["SUMPRODUCT(COUNTIF(A2:A4,A2:A7)*C2:C7)", 71],
  ["SUMPRODUCT(--ISBLANK(A2:A7))", 1],
  ['SUMPRODUCT((TEXT(D2:D7,"mmm")="Apr")*C2:C7)', 32],
  ["SUMPRODUCT(ROUND(C2:C7/4,0))", 23],
  ['SUMPRODUCT(IFERROR(VALUE(SUBSTITUTE(B2:B7,";","")),0))', 163],
  ["SUMPRODUCT(LOOKUP(C2:C7,A10:A12,B10:B12)*C2:C7)", 20.25],
  ["SUMPRODUCT(--ISODD(+C2:C7))", 4],
  ['INDEX(C2:C7,MATCH(TRUE,INDEX(LEN(A2:A7)=7,0),0))', 40],
  ["SUMPRODUCT(COUNT(1/(C2:C7>5)))", 4],
];

describe("cells of a range inside SUMPRODUCT", () => {
  it("are taken one by one, as Excel takes them", async () => {
    const { values } = await typedFormulas(CELLS, CASES.map(([f]) => f));
    expect(CASES.map(([f], i) => [f, values[i]])).toEqual(CASES);
  });

  it("where Excel's function takes no range are left for Excel, and the receipt writes the form that does", async () => {
    const { values, receipt } = await typedFormulas(CELLS, ["SUMPRODUCT(--(WEEKNUM(D2:D7)=15))"]);
    expect(values).toEqual([null]);
    expect(receipt).toContain("WEEKNUM of cells of a range, for which Excel gives #VALUE!: write +D2:D7 there");
  });

  it("are not written for IF to take one by one, and the receipt multiplies by the condition", async () => {
    const formulas = ['SUMPRODUCT(IF(A2:A7="yarrow",C2:C7,0))', 'SUMPRODUCT(IF(A2="yarrow",C2:C7,D2:D7))'];
    const { values, receipt } = await typedFormulas(CELLS, formulas, 1);
    expect(values[0]).toBe(null);
    expect(receipt).toContain('multiply by the condition in its place, as =SUMPRODUCT((A2:A9="x")*B2:B9)');
  });
});
