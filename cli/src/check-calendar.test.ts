// ao check on formulas that count days, months and years one off: weekdays called by another's name, a weekend that is
// Friday and Saturday, March in the second quarter, a month without its last day and an age by the years alone.
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

/** Sheet "Hires": four hires with their day, 3 January 2031 the first, and the fee; the formulas `more` stand from E2 down under `head`, and the first and last day of January in G1 and G2. */
function hires(head: string, more: readonly string[]): string {
  const s = new XSheet("Hires");
  s.cols.push({ min: 1, max: 7, width: 16 });
  s.line(1, 1, ["Day", "Boat", "Fee"].map((v) => ({ v })));
  s.put(1, 5, { v: head });
  s.put(1, 7, { v: 47849, s: { numFmt: "d mmm yyyy" } });
  s.put(2, 7, { v: 47879, s: { numFmt: "d mmm yyyy" } });
  ["Skiff", "Gig", "Punt", "Gig"].forEach((v, k) => s.line(k + 2, 1, [{ v: 47851 + k * 12, s: { numFmt: "d mmm yyyy" } }, { v }, { v: 150 + k * 90 }]));
  more.forEach((f, k) => s.put(k + 2, 5, { f, v: "" }));
  return bookFile("Hires.xlsx", [s]);
}
async function said(head: string, ...formulas: readonly string[]): Promise<string[]> {
  const { text } = await runAo(["check", hires(head, formulas)], { PATH: "" });
  return text.split("\n").filter((l) => /WEEKDAY|quarter after|leaves out|years alone/u.test(l));
}

it("names weekdays called by another's name", async () => {
  expect(await said("Weekday", 'CHOOSE(WEEKDAY(A2),"Mon","Tue","Wed","Thu","Fri","Sat","Sun")')).toEqual([
    '- sheet "Hires", E2: WEEKDAY gives 1 for a Sunday unless it is told otherwise, and the names begin with "Mon": each day is called by another\'s name. Write WEEKDAY(A2,2), which counts from Monday.',
  ]);
  expect(await said("Weekday", 'CHOOSE(WEEKDAY(A2,2),"Sunday","Monday","Tuesday","Wednesday","Thursday","Friday","Saturday")')).toEqual([expect.stringContaining('WEEKDAY gives 1 for a Monday, as its 2 asks, and the names begin with "Sunday": each day is called by another\'s name. Begin the names with the day that counts as 1.')]);
  expect(await said("Weekday", 'TEXT(WEEKDAY(A2,2),"dddd")')).toEqual([expect.stringContaining('Write TEXT(A2,"dddd").')]);
  expect(await said("Weekday", 'CHOOSE(WEEKDAY(A2),"Sun","Mon","Tue","Wed","Thu","Fri","Sat")', 'CHOOSE(WEEKDAY(A3,2),"Mo","Di","Mi","Do","Fr","Sa","So")', 'TEXT(WEEKDAY(A4),"ddd")', 'CHOOSE(WEEKDAY(A5),"Ann","Karl","Tove","Per","Ann","Karl","Tove")')).toEqual([]);
});

it("names a weekend that is Friday and Saturday", async () => {
  expect(await said("Weekend?", 'IF(WEEKDAY(A2)>5,"yes","no")')).toEqual(['- sheet "Hires", E2: `WEEKDAY(A2)>5` takes Friday and Saturday, as WEEKDAY counts from Sunday unless it is told otherwise. Write WEEKDAY(A2,2), which counts from Monday, where the weekend is Saturday and Sunday.']);
  expect(await said("Weekend?", 'IF(WEEKDAY(A2,2)>5,"yes","no")', 'IF(OR(WEEKDAY(A3)=1,WEEKDAY(A3)=7),"yes","no")', 'IF(WEEKDAY(A4)>1,"yes","no")')).toEqual([]);
});

it("says nothing of Friday and Saturday where the heading or the rate it takes is called so", async () => {
  expect(await said("Friday or Saturday night?", 'IF(WEEKDAY(A2)>5,"yes","no")')).toEqual([]);
  const rated = async (label: string): Promise<string[]> => {
    const s = new XSheet("Hires");
    s.line(1, 1, [{ v: "Day" }, { v: "Rate" }, null, { v: label }, { v: 60 }]);
    s.line(2, 1, [{ v: 47851, s: { numFmt: "d mmm yyyy" } }, { f: "IF(WEEKDAY(A2)>=6,$E$1,45)", v: 60 }]);
    return (await runAo(["check", bookFile("Hires.xlsx", [s])], { PATH: "" })).text.split("\n").filter((l) => l.includes("WEEKDAY"));
  };
  expect(await rated("Friday and Saturday")).toEqual([]);
  expect(await rated("Weekend")).toHaveLength(1);
});

it("names a quarter that begins with March", async () => {
  expect(await said("Quarter", '"Q"&(INT(MONTH(A2)/3)+1)')).toEqual(['- sheet "Hires", E2: `INT(MONTH(A2)/3)+1` puts March, June and September into the quarter after their own, and December into a fifth. Write ROUNDUP(MONTH(A2)/3,0).']);
  expect(await said("Quarter", '"Q"&(INT((MONTH(A2)-1)/3)+1)', "ROUNDUP(MONTH(A3)/3,0)", "INT(MONTH(A4)/3)+10")).toEqual([]);
});

it("says nothing of seasons, whose first is March and whose winter stands at both ends", async () => {
  expect(await said("Season", 'CHOOSE(INT(MONTH(A2)/3)+1,"Winter","Spring","Summer","Autumn","Winter")')).toEqual([]);
  expect(await said("Quarter", 'CHOOSE(INT(MONTH(A2)/3)+1,"First","Second","Third","Fourth")')).toHaveLength(1);
});

it("names a month that is cut by its first or its last day", async () => {
  const of = (low: string, high: string): string => `SUMIFS(C2:C5,A2:A5,${low},A2:A5,${high})`;
  expect(await said("January", of('">="&DATE(2031,1,1)', '"<"&DATE(2031,1,31)'))).toEqual(['- sheet "Hires", E2: it takes the days from 1 January 2031 to 31 January 2031 and leaves out 31 January 2031, as "<" does not take the day itself. Write "<=" for "<".']);
  expect(await said("January", of('">"&G1', '"<"&G2'))).toEqual([expect.stringContaining('leaves out both of them, as ">" does not take the day itself. Write ">=" and "<=".')]);
  expect(await said("January", of('">="&DATE(2031,1,1)', '"<"&DATE(2031,2,1)'), of('">="&G1', '"<="&G2'), of('">"&DATE(2030,12,31)', '"<="&DATE(2031,1,31)'))).toEqual([]);
});

it("names an age that is counted by the years alone", async () => {
  expect(await said("Age", "YEAR(TODAY())-YEAR(A2)")).toEqual(['- sheet "Hires", E2: `=YEAR(TODAY())-YEAR(A2)` counts the years alone, and gives a year too many to all whose birthday is still to come this year. Write DATEDIF(A2,TODAY(),"Y").']);
  expect(await said("Seasons", "YEAR(TODAY())-YEAR(A2)")).toEqual([]);
  for (const head of ["Age this year", "Age class"]) expect(await said(head, "YEAR(TODAY())-YEAR(A2)")).toEqual([]);
  expect(await said("Age in years", "YEAR(TODAY())-YEAR(A2)")).toHaveLength(1);
});
