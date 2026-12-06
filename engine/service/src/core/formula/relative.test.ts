import { describe, expect, it } from "vitest";
import { relativeForm } from "./index.ts";

describe("the relative form reads each reference as an offset from the formula's own cell", () => {
  it.for([
    ["D5-C5", 5, 5, "=RC[-1]-RC[-2]"],
    ["D6-C6", 6, 5, "=RC[-1]-RC[-2]"],
    ['IF(C87=0,"",(D87-C87)/C87)', 87, 6, '=IF(RC[-3]=0,"",(RC[-2]-RC[-3])/RC[-3])'],
    ["$D$5*2", 9, 9, "=R5C4*2"],
    ["D$5+$D5", 9, 9, "=R5C[-5]+R[-4]C4"],
    ["SUM(D5:D211)", 212, 4, "=SUM(R[-207]C:R[-1]C)"],
    ["SUM(A:A)", 1, 3, "=SUM(C[-2])"],
    ["SUM(A:B)", 1, 3, "=SUM(C[-2]:C[-1])"],
    ["SUM($A:$B)", 1, 3, "=SUM(C1:C2)"],
    ["SUM(5:5)", 5, 1, "=SUM(R)"],
    ["SUM($5:7)", 5, 1, "=SUM(R5:R[2])"],
    ["Data!A1+'My Sheet'!B2", 1, 1, "=Data!RC+'My Sheet'!R[1]C[1]"],
    ["Rate*Table1[[#This Row],[Q1]]+Data!Fee", 2, 2, "=Rate*Table1[[#This Row],[Q1]]+Data!Fee"],
    ["Sheet1!#REF!+A1", 1, 1, "=Sheet1!#REF!+RC"],
  ] as const)("%s in row %i, column %i is %s", ([formula, row, col, form]) => {
    expect(relativeForm(formula, { row, col })).toBe(form);
  });
  it("formulas filled down one column share one form, and one that departs does not", () => {
    const forms = [5, 6, 7].map((row) => relativeForm(`D${row}-C${row}`, { row, col: 5 }));
    expect([...new Set(forms), relativeForm("D8-C7", { row: 8, col: 5 })]).toEqual([
      "=RC[-1]-RC[-2]",
      "=RC[-1]-R[-1]C[-2]",
    ]);
  });
  it("a formula the tokenizer cannot read has none", () => {
    expect(relativeForm("SUM(A1", { row: 1, col: 1 })).toBeNull();
  });
});
