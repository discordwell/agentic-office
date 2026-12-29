// What becomes of a formula's references when lines go in or out: "r+5x2" puts 2 rows in before row 5 of the formula's own sheet, "Data:c-3x1"
// takes column C out of Data, "@Lines …" is a formula that stands on Lines.
import { expect, test } from "vitest";
import fc from "fast-check";
import { columnLetters, type SheetKey } from "@agentic-office/types";
import { ORDER, parseOp } from "./fixtures/sheets.ts";
import { shiftFormula } from "./index.ts";

const IN: readonly (readonly [formula: string, op: string, now: string])[] = [
  ["A4+$A5+A$6", "r+5x2", "A4+$A7+A$8"],
  ["SUM(A1:A4)+SUM(A1:A5)+SUM(A5:A10)", "r+5x2", "SUM(A1:A4)+SUM(A1:A7)+SUM(A7:A12)"],
  ["SUM(D5:D211)", "r+212x1", "SUM(D5:D211)"],
  ["A:A+4:6+$5:$6", "r+5x2", "A:A+4:8+$7:$8"],
  ["A1048574+A1048575", "r+5x2", "A1048576+#REF!"],
  ["SUM(A5:A1048576)", "r+5x2", "SUM(A7:A1048576)"],
  ['"A5"&A5&INDIRECT("A5")', "r+5x2", '"A5"&A7&INDIRECT("A5")'],
  ["a1+a5\n+A10:A5", "r+5x2", "a1+A7\n+A7:A12"],
  ["INDEX(A1:A9,3):A5", "r+5x2", "INDEX(A1:A11,3):A7"],
  ["B1+$C$1+C$1:E1+B2:Z9", "c+3x1", "B1+$D$1+D$1:F1+B2:AA9"],
  ["B:C+$C:$E+1:1+XFD1+C1:XFD1", "c+3x1", "B:D+$D:$F+1:1+#REF!+D1:XFD1"],
];
const OUT: typeof IN = [
  ["A4+A5+A6+$A$7", "r-5x2", "A4+#REF!+#REF!+$A$5"],
  ["SUM(A1:A6)+SUM(A4:A10)+SUM(A6:A10)", "r-5x2", "SUM(A1:A4)+SUM(A4:A8)+SUM(A5:A8)"],
  ["SUM(A5:A6)+SUM(5:6)+SUM(5:7)", "r-5x2", "SUM(#REF!)+SUM(#REF!)+SUM(5:5)"],
  ["A1:A1048576+A1048576", "r-5x2", "A1:A1048574+A1048574"],
  ["SUM(D5:D211)-D212", "r-4x207", "SUM(D4:D4)-D5"],
  ["A10:A5+(A5,A9)", "r-5x2", "A5:A8+(#REF!,A7)"],
  ["B1:E1+C1:D9+D1:F9+AA1", "c-3x2", "B1:C1+#REF!+C1:D9+Y1"],
  ["C:D+B:E+A:XFD", "c-3x2", "#REF!+B:C+A:XFB"],
];
const ELSEWHERE: typeof IN = [
  ["A5+Data!A5+Sheet1!A5", "Data:r+5x2", "A5+Data!A7+Sheet1!A5"],
  ["A5+Data!A5+SHEET1!A5", "r+5x2", "A7+Data!A5+SHEET1!A7"],
  ["Sheet1!A5+A5", "@Data r+5x2", "Sheet1!A5+A7"],
  ["'My Sheet'!B2:C9+'O''Brien'!C1", "My Sheet:c+3x1", "'My Sheet'!B2:D9+'O''Brien'!C1"],
  ["SUM(Data!A5:A6)+Data!A7", "Data:r-5x2", "SUM(Data!#REF!)+Data!A5"],
  ["[1]Sheet1!A5+[1]!Rate*A5", "r+5x2", "[1]Sheet1!A5+[1]!Rate*A7"],
  ["Rate*Table1[[#This Row],[Q1]:[Q4]]+[@Fee]*A5", "r+5x2", "Rate*Table1[[#This Row],[Q1]:[Q4]]+[@Fee]*A7"],
  ["_xlfn.LET(_xlpm.x,A5,_xlpm.x*2)+_xlfn.ANCHORARRAY(C2)", "r+1x1", "_xlfn.LET(_xlpm.x,A6,_xlpm.x*2)+_xlfn.ANCHORARRAY(C3)"],
  ["SUMIF(Lines!$B$5:$B$211,A3,Lines!D$5:D$211)", "@Summary Lines:c-2x1", "SUMIF(Lines!#REF!,A3,Lines!C$5:C$211)"],
  ["SUM(Jan:Mar!B2)+A5", "Summary:r+1x1", "SUM(Jan:Mar!B2)+A5"],
  ["NotASheet!A5+!A5+Data!#REF!", "r+5x2", "NotASheet!A5+!A5+Data!#REF!"],
];

const errors = (text: string): number => text.split("#REF!").length - 1;

test.each([["in", IN], ["out", OUT], ["in or out on one sheet of several", ELSEWHERE]] as const)("a reference reads the cells it read once lines go %s, and says how many it lost", (_, cases) => {
  const said = cases.map(([formula, op]) => {
    const { site, change } = parseOp(op);
    const r = shiftFormula(formula, site, change);
    return [formula, op, r.ok ? r.text : r.why, r.ok && r.broken.length];
  });
  expect(said).toEqual(cases.map(([formula, op, now]) => [formula, op, now, errors(now) - errors(formula)]));
});

test("lines inside the sheets of a 3D reference are refused, and so is a text that is no formula", () => {
  const why = (formula: string, op: string): unknown => {
    const { site, change } = parseOp(op);
    const r = shiftFormula(formula, site, change);
    return r.ok ? r.text : r.why;
  };
  for (const op of ["Jan:r+1x1", "Feb:r+1x1", "Mar:c-1x1"]) expect(why("SUM(Jan:Mar!B2)", op)).toBe("three_d_reference");
  expect(why("SUM(Mar:Jan!B2)", "Feb:r+1x1")).toBe("three_d_reference");
  for (const text of ["SUM(A5", "A5;A6", "'unclosed!A5", "0:5"]) expect(why(text, "r+5x2")).toBe("unparsed");
});

test("lines put in and the same lines taken out leave every reference as it was", () => {
  const dollar = fc.constantFrom("", "$");
  const row = fc.tuple(dollar, fc.integer({ min: 1, max: 5000 })), col = fc.tuple(dollar, fc.integer({ min: 1, max: 600 }));
  const low = (a: readonly [string, number], b: readonly [string, number]): (readonly [string, number])[] => (a[1] <= b[1] ? [a, b] : [b, a]);
  const area = fc.tuple(row, row, col, col, fc.constantFrom("cell", "area", "rows", "cols"), fc.constantFrom("", "Data!", "'My Sheet'!")).map(([r1, r2, c1, c2, kind, on]) => {
    const [r, s] = low(r1, r2).map(([d, n]) => `${d}${n}`), [c, e] = low(c1, c2).map(([d, n]) => `${d}${columnLetters(n)}`);
    return `${on}${{ cell: `${c}${r}`, area: `${c}${r}:${e}${s}`, rows: `${r}:${s}`, cols: `${c}:${e}` }[kind]}`;
  });
  const change = fc.record({ sheet: fc.constantFrom(1, 2, 3).map((n) => n as SheetKey), axis: fc.constantFrom("row" as const, "col" as const), at: fc.integer({ min: 1, max: 700 }), delta: fc.integer({ min: 1, max: 40 }) });
  const site = { host: 1 as SheetKey, sheets: ORDER };
  fc.assert(
    fc.property(fc.array(area, { minLength: 1, maxLength: 4 }), change, (areas, put) => {
      const formula = `SUM(${areas.join(",")})`;
      const there = shiftFormula(formula, site, put);
      const back = there.ok ? shiftFormula(there.text, site, { ...put, delta: -put.delta }) : there;
      expect(back.ok && back.text).toBe(formula);
    }),
    { numRuns: 200, seed: 7 },
  );
});
