// ao check on days that a sheet shows as the numbers Excel keeps them by: 46203 where a reader looks for 30 June 2026.
import { afterEach, describe, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

async function rawDays(now: string, ...old: string[]): Promise<string[]> {
  const { text } = await runAo(["check", now, ...old.flatMap((o) => ["--against", o])], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("Excel keeps"));
}

const DAY = { numFmt: "dd/mm/yyyy" };
/** Sheet "Baling": a field a row with its lot, the day it was cut and the day it is fetched. */
function book(cut: readonly XCell[], fetched: (row: number) => XCell = (row) => ({ f: `C${row}+14`, s: DAY })): string {
  const s = new XSheet("Baling");
  s.cols.push({ min: 1, max: 4, width: 16 });
  s.line(1, 1, [{ v: "Field" }, { v: "Lot" }, { v: "Cut" }, { v: "Fetched" }]);
  for (const [k, day] of cut.entries()) s.line(k + 2, 1, [{ v: `Field ${k + 1}` }, { v: 46_300 + 7 * k }, day, fetched(k + 2)]);
  return bookFile("Baling.xlsx", [s]);
}
const day = (n: number): XCell => ({ v: n, s: DAY });

describe("ao check on days shown as their numbers", () => {
  it("names each with the day it is, as text and as a number, where its column holds dates", async () => {
    const raw = (): string => book([day(46_200), day(46_201), { v: "46203", s: DAY }, { v: 46_207 }, day(46_210), day(46_212)]);
    const [line, ...rest] = await rawDays(raw());
    expect(rest).toEqual([]);
    expect(line).toContain('sheet "Baling", C4 to C5');
    expect(line).toContain("C4's 46203 is 2026-06-30 and C5's 46207 is 2026-07-04");
    expect(line).toContain("`dd/mm/yyyy`");
    expect(await rawDays(raw(), raw())).toEqual([]);
    expect(await rawDays(raw(), book([46_200, 46_201, 46_203, 46_207, 46_210, 46_212].map(day)))).toHaveLength(1);
  });

  it("names a formula that counts on from a day without a date's format", async () => {
    const cut = [day(46_200), day(46_203)];
    const bare = (): string => book(cut, (row) => ({ f: `C${row}+14` }));
    for (const lines of [await rawDays(bare()), await rawDays(bare(), book(cut))]) {
      expect(lines).toHaveLength(1);
      expect(lines[0]).toContain("D2's 46214 is 2026-07-11 and D3's 46217 is 2026-07-14");
    }
  });

  it("names a formula that picks one of a list's days without a date's format, and none that counts between two", async () => {
    const least = (f: string, v: number, s?: XCell["s"]): string => {
      const sheet = new XSheet("Baling");
      sheet.line(1, 1, [{ v: "Field" }, { v: "Cut" }, { v: "Bales" }]);
      for (const [k, bales] of [310, 295, 340, 305].entries()) sheet.line(k + 2, 1, [{ v: `Field ${k + 1}` }, day(46_200 + 7 * k), { v: bales }]);
      const sums = new XSheet("In short");
      sums.line(1, 1, [{ v: "Bales" }, { f: "SUM(Baling!C2:C5)", v: 1250 }]);
      sums.line(2, 1, [{ v: "The fewest were on" }, { f, v, ...(s === undefined ? {} : { s }) }]);
      return bookFile("Baling.xlsx", [sheet, sums]);
    };
    const picks = "INDEX(Baling!B2:B5,MATCH(MIN(Baling!C2:C5),Baling!C2:C5,0))";
    expect(await rawDays(least(picks, 46_207))).toEqual([expect.stringContaining('sheet "In short", B2: shows a day as the number Excel keeps it by: 46207 is 2026-07-04')]);
    expect(await rawDays(least("MAX(Baling!B2:B5)", 46_221))).toHaveLength(1);
    expect(await rawDays(least(picks, 46_207, DAY))).toEqual([]);
    // A figure of the bales, and one worked out from two days, are none.
    expect(await rawDays(least("MAX(Baling!B2:C5)", 46_221))).toEqual([]);
    expect(await rawDays(least("MAX(Baling!B2:B5)*MIN(Baling!C2:C5)/295", 46_221))).toEqual([]);
  });

  it("takes a column of so much a day for amounts, and one headed by the day for days", async () => {
    const water = (head: string): string => {
      const s = new XSheet("Water");
      s.line(1, 1, [{ v: "Tap" }, { v: head }]);
      for (const [k, v] of [41_200, 43_850, 39_900, 44_100].entries()) s.line(k + 2, 1, [{ v: `Tap ${k + 1}` }, { v }]);
      return bookFile("Water.xlsx", [s]);
    };
    for (const head of ["Loads per day", "Loads a day", "Loads/day"]) expect(await rawDays(water(head)), head).toEqual([]);
    for (const head of ["Day", "Last day"]) expect(await rawDays(water(head)), head).toEqual([expect.stringContaining('sheet "Water", B2 to B5: show days as the numbers')]);
  });

  it("says nothing of an amount among a few dates", async () => {
    const s = new XSheet("Baling");
    for (const [k, [name, cell]] of ([["Cut from", day(46_200)], ["Cut to", day(46_260)], ["Bales", { v: 46_210 }]] as const).entries()) s.line(k + 1, 1, [{ v: name }, cell]);
    expect(await rawDays(bookFile("Baling.xlsx", [s]))).toEqual([]);
  });
});
