// A formula copied to another cell: each part of a reference moves by the distance, one with "$" stays, and one that would leave the sheet is #REF!.
import { parseA1 } from "@agentic-office/types";
import { expect, test } from "vitest";
import { translateFormula, type CellPos } from "./index.ts";

const CASES: readonly (readonly [formula: string, from: string, to: string, there: string])[] = [
  ['IF(C5=0,"",(D5-$C5)/C$5)', "F5", "F87", 'IF(C87=0,"",(D87-$C87)/C$5)'],
  ["SUM(D$5:D5)*Rates!$C$5+Rates!C5", "E5", "E9", "SUM(D$5:D9)*Rates!$C$5+Rates!C9"],
  ["SUMIF($A$5:$A$211,$A3,D$5:D$211)", "B3", "C4", "SUMIF($A$5:$A$211,$A4,E$5:E$211)"],
  ["A1+$A1+A$1", "B2", "B1", "#REF!+#REF!+A$1"],
  ["A1048576+A1048575", "B1", "B2", "#REF!+A1048576"],
  ["XFD1+$XFD1+Z1", "A1", "B1", "#REF!+$XFD1+AA1"],
  ["SUM(A1:A$5)+SUM(D$2:D7)", "D8", "D13", "SUM(A$5:A6)+SUM(D$2:D12)"],
  ["SUM(5:5)+SUM($5:$5)+SUM(5:$7)", "A10", "A13", "SUM(8:8)+SUM($5:$5)+SUM($7:8)"],
  ["SUM(B:B)+SUM($B:B)+SUM(5:5)", "C1", "E1", "SUM(D:D)+SUM($B:D)+SUM(5:5)"],
  ["SUM(A:XFD)", "A10", "B10", "SUM(#REF!)"],
  ["[1]Rates!B5+SUM(Jan:Mar!B5)+'O''Brien'!A5", "C5", "D6", "[1]Rates!C6+SUM(Jan:Mar!C6)+'O''Brien'!B6"],
  ['Rate*Table1[[#This Row],[Q1]]&"A5"&A5+#REF!', "B5", "B6", 'Rate*Table1[[#This Row],[Q1]]&"A5"&A6+#REF!'],
  ["A5 B1:B9+{1,2;3,4}+a5%", "C5", "C6", "A6 B2:B10+{1,2;3,4}+A6%"],
  ["_xlfn.ANCHORARRAY(A2)+_xlfn.LET(_xlpm.x,A5,_xlpm.x*2)", "C2", "C3", "_xlfn.ANCHORARRAY(A3)+_xlfn.LET(_xlpm.x,A6,_xlpm.x*2)"],
];

test("a formula filled to another cell moves its relative parts, keeps those with $, and is #REF! past the sheet's edge", () => {
  const cell = (a1: string): CellPos => {
    const p = parseA1(a1);
    return p.ok ? { row: p.range.top, col: p.range.left } : { row: 0, col: 0 };
  };
  const errors = (t: string): number => t.split("#REF!").length - 1;
  const said = CASES.map(([formula, from, to]) => [formula, translateFormula(formula, cell(from), cell(to))]);
  expect(said).toEqual(CASES.map(([formula, , , there]) => [formula, { text: there, offGrid: errors(there) - errors(formula) }]));
});
