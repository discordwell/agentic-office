// ao check on hours, which Excel holds as parts of a day: a total past 24 hours under "h:mm", hours times a rate, a shift
// over midnight, and lengths of time that are the start less the end.
import { afterEach, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const [TIME, MONEY] = [{ numFmt: "h:mm" }, { numFmt: "£#,##0.00" }] as const;
const CREW = ["Ann Teal", "Karl Wren", "Tove Berg", "Per Strand"];
/** Sheet "Shifts": who worked from `start` to `end`, 0.25 for 6 am, the hours in D and what `more` gives a row from E on; `last` under them. */
function shifts(start: number, end: number, more: (row: number) => readonly XCell[] = () => [], heads: readonly string[] = [], last: readonly XCell[] = [], hours = (row: number) => `C${row}-B${row}`): string {
  const s = new XSheet("Shifts");
  s.cols.push({ min: 1, max: 8, width: 14 });
  s.line(1, 1, ["Name", "Start", "End", "Hours", ...heads].map((v) => ({ v })));
  CREW.forEach((v, k) => s.line(k + 2, 1, [{ v }, { v: start, s: TIME }, { v: end, s: TIME }, { f: hours(k + 2), v: end - start, s: TIME }, ...more(k + 2)]));
  if (last.length > 0) s.line(CREW.length + 2, 1, last);
  return bookFile("Shifts.xlsx", [s]);
}
async function said(file: string): Promise<string[]> {
  const { text } = await runAo(["check", file], { PATH: "" });
  return text.split("\n").filter((l) => /hours|midnight|below nothing/u.test(l));
}

it("names a total of hours whose format leaves out each full day", async () => {
  const total = (numFmt: string): readonly XCell[] => [{ v: "Total" }, { v: "" }, { v: "" }, { f: "SUM(D2:D5)", v: 1.25, s: { numFmt } }];
  expect(await said(shifts(0.3125, 0.625, () => [], [], total("h:mm")))).toEqual([
    '- sheet "Shifts", D6: the hours add up to 30:00, and the format "h:mm" leaves out each full day: D6 shows "6:00". Give the cells the format "[h]:mm", which counts on past 24 hours.',
  ]);
  expect(await said(shifts(0.3125, 0.625, () => [], [], total("[h]:mm")))).toEqual([]);
});

it("names hours times a rate, typed or in a cell, that are a 24th of the pay", async () => {
  const one = await said(shifts(0.3125, 0.625, (r) => [{ f: `D${r}*12`, v: 3.75, s: MONEY }], ["Pay"]));
  expect(one).toEqual([
    '- sheet "Shifts", E2 to E5: `=D2*12` takes the hours in D2 for what Excel holds, a part of a day: 7:30 is 0.3125 there, so that E2 comes to £3.75, a 24th of what is meant. Multiply by 24 as well.',
  ]);
  expect(await said(shifts(0.3125, 0.625, (r) => [{ v: 12, s: MONEY }, { f: `ROUND(D${r}*E${r},2)`, v: 3.75, s: MONEY }], ["Rate", "Pay"]))).toHaveLength(1);
});

it("says nothing of hours times 24, of a time put together so many times, or of a price a day", async () => {
  expect(await said(shifts(0.3125, 0.625, (r) => [{ f: `D${r}*24*12`, v: 90, s: MONEY }, { f: `D${r}*1440`, v: 450 }], ["Pay", "Minutes"]))).toEqual([]);
  expect(await said(shifts(0.25, 0.3125, (r) => [{ v: 4 }, { f: `D${r}*E${r}`, v: 0.25, s: TIME }], ["Laps", "In all"]))).toEqual([]);
  expect(await said(shifts(0.25, 0.75, (r) => [{ v: 96, s: MONEY }, { f: `D${r}*E${r}`, v: 48, s: MONEY }], ["A day", "Due"]))).toEqual([]);
});

it("names shifts over midnight, whose length Excel cannot show", async () => {
  expect(await said(shifts(0.9375, 0.25))).toEqual([
    '- sheet "Shifts", D2 to D5: the end stands before the start, as in a shift over midnight, and Excel shows a time below nothing as "#####" (D2: `=C2-B2`). Have it go on past midnight, `=MOD(C2-B2,1)`.',
  ]);
});

it("names lengths that are the start less the end in every row, and no days that may be below nothing", async () => {
  const jobs = (head: string): string => {
    const [s, day] = [new XSheet("Jobs"), { numFmt: "d mmm yyyy" }] as const;
    s.cols.push({ min: 1, max: 4, width: 14 });
    s.line(1, 1, ["Job", "Began", "Ended", head].map((v) => ({ v })));
    ["Slip", "Loft", "Mast", "Keel"].forEach((v, k) => s.line(k + 2, 1, [{ v }, { v: 47910 + k * 4, s: day }, { v: 47917 + k * 5, s: day }, { f: `B${k + 2}-C${k + 2}`, v: -7 - k }]));
    return bookFile("Jobs.xlsx", [s]);
  };
  expect(await said(jobs("Days taken"))).toEqual(['- sheet "Jobs", D2 to D5: under "Days taken" every row is below nothing, -7 in D2: `=B2-C2` takes the end from the start. Turn the two round.']);
  expect(await said(jobs("Days left"))).toEqual([]);
});
