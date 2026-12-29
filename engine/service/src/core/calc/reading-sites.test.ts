// The places where a formula takes words for a number, by Excel's order of the operators. A comparison and a join take none.
import { expect, it } from "vitest";
import { planOf } from "./reading-sites.ts";

const SITES: Readonly<Record<string, readonly string[] | null>> = {
  "TIMEVALUE(C2)*24": ["time:TIMEVALUE(C2)"], '"7:00pm"*1+DATEVALUE(B2)': ['number:"7:00pm"', "date:DATEVALUE(B2)"],
  "-A1^2": ["number:A1"], "A1*-B1%": ["number:A1", "number:B1"], "A1&B1*2": ["number:B1"], "A1>B1": [],
  "HOUR(B2)+LEN(B2)": ["number:B2"], 'SIN(B2)&IF(A1>0,"x",VALUE(A2))': ["argument:B2", "value:VALUE(A2)"],
  // Words written or made straight into a sum count, and those that a reference reaches do not.
  'SUM(A1:A3,"5"&"0",B1)': ['total:"5"&"0"'], 'COUNT("7:00 pm",A1)+MAX(A1)': ['readable:"7:00 pm"'], 'TEXT(A2,"h:mm")': ["readable:A2"],
  "SUM(A1:A3 B2:B3)": null,
};

it("finds each place, and none in a formula with an intersection", () => {
  const found = Object.keys(SITES).map((f) => [f, planOf(f)?.sites.map((s) => `${s.as}:${f.slice(s.span[0], s.span[1])}`) ?? null]);
  expect(Object.fromEntries(found)).toEqual(SITES);
});
