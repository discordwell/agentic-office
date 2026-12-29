import { expect, test } from "vitest";
import { Forms, relativeForm } from "./index.ts";

test("a formula's form reads each reference as a distance from its own cell, so a filled column has one", () => {
  const cases = [
    ['IF(C87=0,"",(D87-C87)/C87)', 87, 6, '=IF(RC[-3]=0,"",(RC[-2]-RC[-3])/RC[-3])'],
    ["D$5+$D5*$D$5", 9, 9, "=R5C[-5]+R[-4]C4*R5C4"],
    ["SUM(D5:D211)", 212, 4, "=SUM(R[-207]C:R[-1]C)"],
    ["SUM(A:B)+SUM($A:$B)+SUM(A:A)", 1, 3, "=SUM(C[-2]:C[-1])+SUM(C1:C2)+SUM(C[-2])"],
    ["SUM(5:5)+SUM($5:7)", 5, 1, "=SUM(R)+SUM(R5:R[2])"],
    ["Data!A1+'My Sheet'!B2+Sheet1!#REF!", 1, 1, "=Data!RC+'My Sheet'!R[1]C[1]+Sheet1!#REF!"],
    ["Rate*Table1[[#This Row],[Q1]]", 2, 2, "=Rate*Table1[[#This Row],[Q1]]"],
  ] as const;
  expect(cases.map(([f, row, col]) => relativeForm(f, { row, col }))).toEqual(cases.map(([, , , form]) => form));
  expect(relativeForm("SUM(A1", { row: 1, col: 1 })).toBeNull();
});

test("two formulas share a form where they read alike from their own cells, whatever stands in brackets and quotes", () => {
  const given: readonly (readonly [stored: string, row: number])[] = [
    ["B2*2", 2], ["B3*2", 3], ["B2*2", 3], ["$B$2*2", 3], ["Table25[[#This Row],[Q1]]*B2", 2], ["Table25[[#This Row],[Q1]]*B3", 3], ["Table25[[#This Row],[Q2]]*B3", 3], ["Table25[[B3]:[B4]]", 3],
    ["Table25[[B3]:[B4]]", 4], ["Table25['[B3']]+B3", 3], ["Table25['[B3']]+B3", 4], ["[1]Rates!B2", 2], ['SUM(2:2)&"B2"', 2], ['SUM(3:3)&"B2"', 3], ["SUM(Q1:Q4!B2)", 2], ["SUM(Q2:Q4!B3)", 3], ["B2+)", 2],
  ];
  const forms = new Forms({ key: () => null });
  expect(given.map(([f, row]) => forms.of(f, { row, col: 3 }).relative)).toEqual(given.map(([f, row]) => relativeForm(f, { row, col: 3 }) ?? `=${f}`));
  expect(forms.of("Table25[[#This Row],[Q1]]*B2", { row: 2, col: 3 })).toBe(forms.of("Table25[[#This Row],[Q1]]*B3", { row: 3, col: 3 }));
});
