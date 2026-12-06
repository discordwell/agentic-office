import { describe, expect, it } from "vitest";
import { shownFormula, storedFormula } from "./index.ts";

// [as the file holds it, as a person sees it]. Excel's own forms: _xlfn.SINGLE( ) is shown as @, _xlfn.ANCHORARRAY( )
// as #, and LET's and LAMBDA's parameters carry _xlpm. in the file only.
const PAIRS = [
  ["SUM(A1:A9)", "SUM(A1:A9)"],
  ["_xlfn.XLOOKUP(A2,B:B,C:C)", "XLOOKUP(A2,B:B,C:C)"],
  ["_xlfn._xlws.SORT(A2:A9)", "SORT(A2:A9)"],
  ["_xlfn._xlws.FILTER(A2:C9,B2:B9>0)", "FILTER(A2:C9,B2:B9>0)"],
  ["_xlfn.STDEV.S(A1:A9)+_xlfn.CONCAT(B1,C1)", "STDEV.S(A1:A9)+CONCAT(B1,C1)"],
  ["_xlfn.IFS(A1>0,1,TRUE,0)", "IFS(A1>0,1,TRUE,0)"],
  ["_xlfn.SINGLE(A1:A10)", "@A1:A10"],
  ["_xlfn.SINGLE(Data!A1:A10)*2", "@Data!A1:A10*2"],
  ["_xlfn.SINGLE(INDEX(A:A,2))", "@INDEX(A:A,2)"],
  ["_xlfn.SINGLE(A1:A9+B1:B9)", "@(A1:A9+B1:B9)"],
  ["_xlfn.ANCHORARRAY(C2)", "C2#"],
  ["SUM(_xlfn.ANCHORARRAY(Data!C2))", "SUM(Data!C2#)"],
  ["_xlfn.LET(_xlpm.x,A1,_xlpm.x*2)", "LET(x,A1,x*2)"],
  [
    "_xlfn.LET(_xlpm.rate,Rates!$C$5,_xlpm.base,D5,_xlpm.base*(1+_xlpm.rate))",
    "LET(rate,Rates!$C$5,base,D5,base*(1+rate))",
  ],
  ["_xlfn.LAMBDA(_xlpm.a,_xlpm.b,_xlpm.a+_xlpm.b)(1,2)", "LAMBDA(a,b,a+b)(1,2)"],
  ["Rate*D5", "Rate*D5"],
  ['"_xlfn.XLOOKUP("&A1', '"_xlfn.XLOOKUP("&A1'],
] as const;

describe("a person sees no prefix, and the file holds each one the catalog names", () => {
  it.for(PAIRS)("%s is shown as %s", ([stored, shown]) => {
    expect(shownFormula(stored)).toBe(shown);
  });
  it.for(PAIRS)("%s is stored from %s", ([stored, shown]) => {
    expect(storedFormula(shown)).toBe(stored);
  });
  it("a function the catalog lacks gets no prefix, and one already prefixed keeps its own", () => {
    expect(storedFormula("MYFUNC(A1)+_xlfn.XLOOKUP(A1,B:B,C:C)")).toBe(
      "MYFUNC(A1)+_xlfn.XLOOKUP(A1,B:B,C:C)",
    );
  });
  it("a user-defined function's _xludf. is not shown", () => {
    expect(shownFormula("_xludf.MYFUNC(A1)")).toBe("MYFUNC(A1)");
  });
  it("text the tokenizer cannot read is shown and stored as it is", () => {
    expect([shownFormula("_xlfn.XLOOKUP(A1"), storedFormula("XLOOKUP(A1")]).toEqual([
      "_xlfn.XLOOKUP(A1",
      "XLOOKUP(A1",
    ]);
  });
});
