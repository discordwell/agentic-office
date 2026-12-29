// What the file holds and a person sees: _xlfn.SINGLE( ) is @, _xlfn.ANCHORARRAY( ) is #, and the parameters of LET and LAMBDA carry _xlpm. in the file only.
import { expect, test } from "vitest";
import { shownFormula, storedFormula } from "./index.ts";

const PAIRS = [
  ["SUM(A1:A9)+Rate*D5", "SUM(A1:A9)+Rate*D5"],
  ["_xlfn.XLOOKUP(A2,B:B,C:C)", "XLOOKUP(A2,B:B,C:C)"],
  ["_xlfn._xlws.FILTER(A2:C9,B2:B9>0)+_xlfn._xlws.SORT(A2:A9)", "FILTER(A2:C9,B2:B9>0)+SORT(A2:A9)"],
  ["_xlfn.STDEV.S(A1:A9)+_xlfn.CONCAT(B1,C1)", "STDEV.S(A1:A9)+CONCAT(B1,C1)"],
  ["_xlfn.SINGLE(Data!A1:A10)*2", "@Data!A1:A10*2"],
  ["_xlfn.SINGLE(INDEX(A:A,2))", "@INDEX(A:A,2)"],
  ["_xlfn.SINGLE(A1:A9+B1:B9)", "@(A1:A9+B1:B9)"],
  ["SUM(_xlfn.ANCHORARRAY(Data!C2))", "SUM(Data!C2#)"],
  ["_xlfn.LET(_xlpm.rate,Rates!$C$5,_xlpm.base,D5,_xlpm.base*(1+_xlpm.rate))", "LET(rate,Rates!$C$5,base,D5,base*(1+rate))"],
  ["_xlfn.LAMBDA(_xlpm.a,_xlpm.b,_xlpm.a+_xlpm.b)(1,2)", "LAMBDA(a,b,a+b)(1,2)"],
  ['"_xlfn.XLOOKUP("&A1', '"_xlfn.XLOOKUP("&A1'],
  ["_xlfn.XLOOKUP(A1", "_xlfn.XLOOKUP(A1"],
] as const;

test("a person sees no prefix, and the file holds each one that Excel gives a function", () => {
  expect(PAIRS.map(([stored]) => shownFormula(stored))).toEqual(PAIRS.map(([, shown]) => shown));
  expect(PAIRS.map(([, shown]) => storedFormula(shown))).toEqual(PAIRS.map(([stored]) => stored));
  expect(storedFormula("MYFUNC(A1)+_xlfn.XLOOKUP(A1,B:B,C:C)")).toBe("MYFUNC(A1)+_xlfn.XLOOKUP(A1,B:B,C:C)");
  expect(shownFormula("_xludf.MYFUNC(A1)")).toBe("MYFUNC(A1)");
});
