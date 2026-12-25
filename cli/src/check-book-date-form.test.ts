// ao check on days that a script wrote under a column of dates in its program's own form, "2027-03-23 0:00:00": named
// with the column's format, also where they show ###, as a wider column would leave them in the wrong form.
import { afterEach, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

async function findings(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const DAY = "dd/mm/yyyy";
const PROGRAM = "yyyy-mm-dd h:mm:ss";
const day = (n: number, numFmt = DAY): XCell => ({ v: n, s: { numFmt } });
/** Sheet "Outings": a line an outing, its day in a column `width` wide. */
function book(days: readonly XCell[], width: number): string {
  const s = new XSheet("Outings");
  s.cols.push({ min: 1, max: 1, width }, { min: 2, max: 3, width: 14 });
  s.line(1, 1, [{ v: "Day" }, { v: "Boat" }, { v: "Rowers" }]);
  days.forEach((d, k) => s.line(k + 2, 1, [d, { v: `Boat ${k + 1}` }, { v: 4 + (k % 3) }]));
  return bookFile("Outings.xlsx", [s]);
}
const FIVE = [0, 7, 14, 21, 28].map((k) => day(46_440 + k));

it("names the days and their column's format, in a wide column and in one where they show ###", async () => {
  const added = [day(46_475, PROGRAM), day(46_482, PROGRAM)];
  for (const width of [24, 12])
    expect(await findings(book([...FIVE, ...added], width), book(FIVE, width))).toEqual([
      '- sheet "Outings", A7 to A8: dates in another form than the others of their column: "2027-03-29 0:00:00" in A7, which would be "29/03/2027" in theirs. Give them their column\'s number format, `dd/mm/yyyy`.',
    ]);
});

it("says nothing of a time of its own, of a column in several forms, or of days that stood so", async () => {
  const mixed = [...FIVE.slice(0, 3), day(46_461, "d mmm yyyy"), day(46_468, "d mmm yyyy")];
  for (const [now, was] of [
    [[...FIVE, day(46_475.5, PROGRAM)], FIVE],
    [[...mixed, day(46_475, PROGRAM)], mixed],
    [[...FIVE, day(46_475, PROGRAM), day(46_482)], [...FIVE, day(46_475, PROGRAM)]],
    [[...FIVE, day(46_475)], FIVE],
  ] as const)
    expect(await findings(book(now, 24), book(was, 24))).toEqual([]);
});

it("still names a column too narrow for days in its own form", async () => {
  expect(await findings(book([...FIVE, day(46_475)], 6), book(FIVE, 12))).toEqual([expect.stringMatching(/show ###, not their values\. Width \d+ shows them/u)]);
});

it("names a column whose days all show a midnight, with the width a day needs, and none that tells a time or stood so", async () => {
  const own = [0, 7, 14].map((k) => day(46_440 + k, PROGRAM));
  const alone = async (now: string): Promise<string[]> => (await runAo(["check", now], { PATH: "" })).text.split("\n").filter((l) => l.startsWith("- "));
  const said = '- sheet "Outings", A2 to A4: days that each show the midnight a program puts behind it, "2027-02-22 0:00:00". Give them a day\'s number format, `yyyy-mm-dd` or the one of the workbook\'s other dates';
  expect(await alone(book(own, 24))).toEqual([`${said}.`]);
  // Where the column is too narrow the days show ###, which the same line mends.
  expect(await alone(book(own, 9))).toEqual([`${said}, and column A a width of 11.`]);
  expect(await alone(book([...own, day(46_461.5, PROGRAM)], 24))).toEqual([]);
  expect(await alone(book(own.map((d) => ({ ...d, s: { numFmt: "yyyy-mm-dd" } })), 24))).toEqual([]);
  expect(await findings(book([...own, day(46_461, PROGRAM)], 24), book(own, 24))).toEqual([]);
});
