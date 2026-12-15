// The places a formula converts a text, by Excel's precedence: each written as how it reads the text and the
// characters Excel's reading takes the place of. A comparison and a join convert nothing.
import { describe, expect, it } from "vitest";
import { planOf } from "./reading-sites.ts";

const sites = (f: string): string[] | null =>
  planOf(f)?.sites.map((s) => `${s.as}:${f.slice(s.span[0], s.span[1])}`) ?? null;

describe("where a formula converts a text", () => {
  it("is the call of TIMEVALUE, DATEVALUE or VALUE, and each operand of arithmetic", () => {
    expect(sites("TIMEVALUE(C2)*24")).toEqual(["time:TIMEVALUE(C2)"]);
    expect(sites('"7:00pm"*1+DATEVALUE(B2)')).toEqual(['number:"7:00pm"', "date:DATEVALUE(B2)"]);
  });

  it("follows Excel's precedence: negation before a power, a percent, and a join last", () => {
    expect(sites("-A1^2")).toEqual(["number:A1"]);
    expect(sites("A1*-B1%")).toEqual(["number:A1", "number:B1"]);
    expect(sites("A1&B1*2")).toEqual(["number:B1"]);
    expect(sites("A1>B1")).toEqual([]);
  });

  it("is a function's number argument, or a value it may not take as a number", () => {
    expect(sites("HOUR(B2)+LEN(B2)")).toEqual(["number:B2"]);
    expect(sites('SIN(B2)&IF(A1>0,"x",VALUE(A2))')).toEqual(["argument:B2", "value:VALUE(A2)"]);
  });

  it("is a text written or made straight into SUM, COUNT or TEXT, and no text a reference reaches", () => {
    expect(sites('SUM(A1:A3,"5"&"0",B1)')).toEqual(['total:"5"&"0"']);
    expect(sites('COUNT("7:00 pm",A1)+MAX(A1)')).toEqual(['readable:"7:00 pm"']);
    expect(sites('TEXT(A2,"h:mm")')).toEqual(["readable:A2"]);
  });

  it("is not read in a formula with an intersection", () => {
    expect(sites("SUM(A1:A3 B2:B3)")).toBeNull();
  });
});
