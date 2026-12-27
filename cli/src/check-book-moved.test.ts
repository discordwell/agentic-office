// ao check on a workbook whose rows or columns a script put in or took out: such a script moves the cells and leaves
// every formula as it was, which then reads other cells, or its own.
import { afterEach, describe, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

async function findings(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const CATCH = [["Pilchard", 12, 340, 18], ["Sprat", 9, 210, 11], ["Gurnard", 7, 185, 36], ["Ling", 3, 95, 28]] as const;
type Row = readonly (XCell | null)[];
/** The haul of a week: a line a fish with its worth, a total under them and a mean under that, as rows of cells. */
const WEEK: readonly Row[] = [
  [{ v: "Fish" }, { v: "Crates" }, { v: "Weight" }, { v: "Price" }, { v: "Worth" }],
  ...CATCH.map(([name, crates, weight, price], k): Row => [{ v: name }, { v: crates }, { v: weight }, { v: price }, { f: `B${k + 2}*D${k + 2}`, v: crates * price }]),
  [{ v: "Total" }, { f: "SUM(B2:B5)", v: 31 }, { f: "SUM(C2:C5)", v: 830 }, null, { f: "SUM(E2:E5)", v: 651 }],
  [{ v: "Mean" }, { f: "AVERAGE(B2:B5)", v: 7.75 }],
];
function book(rows: readonly Row[], ...others: XSheet[]): string {
  const s = new XSheet("Hauls");
  s.cols.push({ min: 1, max: 7, width: 14 });
  for (const [k, row] of rows.entries()) s.line(k + 1, 1, [...row]);
  return bookFile("Hauls.xlsx", [s, ...others]);
}
const without = <T>(of: readonly T[], at: number): T[] => of.filter((_, k) => k !== at);
const withCol = (rows: readonly Row[], at: number, cells: Row): Row[] => rows.map((r, k) => [...r.slice(0, at), cells[k] ?? null, ...r.slice(at)]);

describe("ao check on a workbook whose rows or columns moved and left its formulas behind", () => {
  it("names the formulas that read other columns since one was taken out", async () => {
    const lines = await findings(book(WEEK.map((r) => without(r, 2))), book(WEEK));
    expect(lines[0]).toBe(
      '- sheet "Hauls", D2, D3, D4 and 2 more: their formulas read other cells than before: columns moved and `=B2*D2` stayed as it was, while what it read in D2 stands in C2 now. Make each read the cells it read before.',
    );
  });

  it("names those that read other columns since one of figures was put in", async () => {
    const boxes: Row = [{ v: "Boxes" }, { v: 4 }, { v: 3 }, { v: 2 }, { v: 1 }];
    const lines = await findings(book(withCol(WEEK, 1, boxes)), book(WEEK));
    expect(lines[0]).toBe(
      '- sheet "Hauls", F2, F3, F4 and 5 more: their formulas read other cells than before: columns moved and `=B2*D2` stayed as it was, while what it read in B2 stands in C2 now. Make each read the cells it read before.',
    );
  });

  it("names those that read whole columns of another sheet, which stand a column further now", async () => {
    const tally = new XSheet("Tally");
    tally.cols.push({ min: 1, max: 2, width: 14 });
    tally.line(1, 1, [{ v: "Sprat" }, { f: "SUMIF(Hauls!A:A,A1,Hauls!C:C)", v: 210 }]);
    const lines = await findings(book(withCol(WEEK, 2, [{ v: "Boxes" }, { v: 4 }, { v: 3 }, { v: 2 }, { v: 1 }]), tally), book(WEEK, tally));
    expect(lines).toContain(
      '- sheet "Tally", B1: its formula reads other cells than before: columns moved and `=SUMIF(Hauls!A:A,A1,Hauls!C:C)` stayed as it was, while what it read in Hauls!C:C stands in Hauls!D:D now. Make it read the cells it read before.',
    );
  });

  it("names a total that takes itself in since a row above it was taken out, and the mean that takes the total in", async () => {
    const lines = await findings(book(without(WEEK, 4)), book(WEEK));
    expect(lines).toEqual([
      '- sheet "Hauls", B5, C5, E5 and 1 more: their formulas read other cells than before: rows moved and `=SUM(B2:B5)` stayed as it was, while what it read in B2:B5 stands in B2:B4 now. Make each read the cells it read before.',
    ]);
  });

  it("names those of another sheet that read one row of a list that was sorted, whichever way the row went", async () => {
    const sorted = ["Gurnard", "Ling", "Pilchard", "Sprat"].map((fish, k) => (WEEK.find(([name]) => name?.v === fish) ?? []).map((c, col) => (col === 4 ? { ...c, f: `B${k + 2}*D${k + 2}` } : c)));
    const tally = (gurnard: string, ling: string): XSheet => {
      const s = new XSheet("Tally");
      s.cols.push({ min: 1, max: 2, width: 14 });
      s.line(1, 1, [{ v: "Gurnard" }, { f: `Hauls!C${gurnard}`, v: 185 }]);
      s.line(2, 1, [{ v: "Ling" }, { f: `Hauls!C${ling}`, v: 95 }]);
      return s;
    };
    const now = [WEEK[0] ?? [], ...sorted, ...WEEK.slice(5)];
    expect(await findings(book(now, tally("4", "5")), book(WEEK, tally("4", "5")))).toContain(
      '- sheet "Tally", B1 and B2: their formulas read other cells than before: rows moved and `=Hauls!C4` stayed as it was, while what it read in Hauls!C4 stands in Hauls!C2 now. Make each read the cells it read before.',
    );
    expect(await findings(book(now, tally("2", "3")), book(WEEK, tally("4", "5")))).toEqual([]);
  });

  it("says nothing where the formulas moved with their cells, nor of months rolled on by a column", async () => {
    const months = (from: number): Row[] => [
      [{ v: "Fish" }, ...[0, 1, 2].map((k): XCell => ({ v: `Month ${from + k}` }))],
      ...CATCH.map(([name, crates]): Row => [{ v: name }, ...[0, 1, 2].map((k): XCell => ({ v: crates * (from + k) }))]),
    ];
    const last = new XSheet("Last month");
    last.cols.push({ min: 1, max: 2, width: 14 });
    last.line(1, 1, [{ v: "Pilchard" }, { f: "Hauls!D2" }]);
    expect((await findings(book(months(2), last), book(months(1), last))).filter((l) => l.includes("read other cells"))).toEqual([]);
    const moved = WEEK.map((r, k): Row => without(r, 2).map((c, col) => (col === 3 && k > 0 && k < 5 ? { f: `B${k + 1}*C${k + 1}`, v: 1 } : c)));
    moved[5] = [{ v: "Total" }, { f: "SUM(B2:B5)", v: 31 }, null, { f: "SUM(D2:D5)", v: 651 }];
    expect((await findings(book(moved), book(WEEK))).filter((l) => l.includes("read other cells"))).toEqual([]);
  });

  it("takes no line of a block for the one that stood there, where other blocks hold the same names", async () => {
    // Two blocks of the same fish: what each costs, by the crates the second block holds. A line of its own is put into the first.
    const blocks = (put: number): Row[] => {
      const names = put === 0 ? ["Pilchard", "Sprat", "Ling"] : ["Pilchard", "Brill", "Sprat", "Ling"];
      const crates = (k: number): number => 6 + put + k;
      const cost = names.map((name, k): Row => (name === "Brill" ? [{ v: name }, { v: 5 }] : [{ v: name }, { f: `B${crates(put > 0 && k > 0 ? k - 1 : k)}*40`, v: 40 }]));
      const held = ["Pilchard", "Sprat", "Ling"].map((name, k): Row => [{ v: name }, { f: `${k + 1}*1`, v: k + 1 }]);
      return [[{ v: "Cost" }, { v: "Sum" }], ...cost, [{ v: "Crates" }], ...held];
    };
    expect((await findings(book(blocks(1)), book(blocks(0)))).filter((l) => l.includes("read other cells"))).toEqual([]);
  });

  it("takes no numbered line for the one that stood there, where the whole block moved down", async () => {
    // Five turns, each the double of what was kept in the same turn further down, and two lines put in over them.
    const turns = (put: number): Row[] => {
      const line = (from: number, k: number, ...rest: Row): Row => [k === 0 ? { v: 1 } : { f: `A${from + k - 1}+1`, v: k + 1 }, ...rest];
      const [first, kept] = [3 + put, 9 + put];
      return [
        [{ v: "Quay dues" }],
        ...["Slip fee", "Crane fee"].slice(0, put).map((v): Row => [{ v }]),
        [{ v: "Turns" }],
        ...[0, 1, 2, 3, 4].map((k) => line(first, k, { v: 0 }, { f: `B${kept + k}*2`, v: k * 6 })),
        [{ v: "Kept" }],
        ...[0, 1, 2, 3, 4].map((k) => line(kept, k, { v: k * 3 })),
      ];
    };
    expect(await findings(book(turns(2)), book(turns(0)))).toEqual([]);
  });

  it("names no error that stood in the row before others were put in over it", async () => {
    const shares = (...boats: readonly string[]): Row[] => [
      [{ v: "Boat" }, { v: "Hires" }],
      ...boats.map((v, k): Row => [{ v }, { v: v.length }, { f: `B${k + 2}/$B$${boats.length + 3}`, v: { error: "#DIV/0!" } }]),
      [],
      [{ v: "Boats lent out" }, { v: 0 }],
    ];
    expect(await findings(book(shares("Dory", "Skiff", "Gig", "Punt")), book(shares("Skiff", "Gig", "Punt")))).toEqual([]);
  });

  describe("where what reads a list by its place stayed", () => {
    /** A log of a meter under its heading, a reading a day, and a sheet that reads some of it. */
    const log = (days: readonly number[], ...lines: readonly Row[]): string => {
      const [s, now] = [new XSheet("Log"), new XSheet("Now")];
      for (const x of [s, now]) x.cols.push({ min: 1, max: 3, width: 24 });
      s.line(1, 1, [{ v: "Day" }, { v: "Meter" }]);
      for (const [k, d] of days.entries()) s.line(k + 2, 1, [{ v: d, s: DAY }, { v: 9000 + (d - 48_000) * 7 }]);
      lines.forEach((cells, k) => now.line(k + 1, 1, [...cells]));
      return bookFile("Log.xlsx", [s, now]);
    };
    const DAY = { numFmt: "dd/mm/yyyy" };
    const DAYS = [48_050, 48_040, 48_030, 48_020, 48_010];
    const read = (what: string, f: string): Row => [{ v: what }, { f, v: 9350 }];
    const stuck = async (now: string, old: string): Promise<string[]> => (await findings(now, old)).filter((l) => l.includes("read other cells") || l.includes("reads other cells"));

    it("says nothing of the last entry of a log that gets its newest on top, nor of months of which the first went as another came", async () => {
      const latest = [read("Last reading", "Log!B2"), read("Since the one before", "Log!B2-Log!B3")];
      expect(await stuck(log([48_060, ...DAYS], ...latest), log(DAYS, ...latest))).toEqual([]);
      expect(await stuck(log([48_070, 48_060, ...DAYS], ...latest), log(DAYS, ...latest))).toEqual([]);
      const [months, last] = [DAYS.toReversed(), [read("Last month", "Log!B6"), read("Change", "Log!B6-Log!B5")]];
      expect(await stuck(log([...months.slice(1), 48_060], ...last), log(months, ...last))).toEqual([]);
      expect(await stuck(log([...months.slice(2), 48_060, 48_070], ...last), log(months, ...last))).toEqual([]);
    });

    it("names what reads one entry that it calls by its day, and what reads a list that a row came into elsewhere or with no order", async () => {
      const [first] = DAYS;
      const called: Row = [{ v: first ?? 0, s: DAY }, { f: "Log!B2", v: 9350 }];
      expect(await stuck(log([48_060, ...DAYS], called), log(DAYS, called))).toEqual([
        '- sheet "Now", B1: its formula reads other cells than before: rows moved and `=Log!B2` stayed as it was, while what it read in Log!B2 stands in Log!B3 now. Make it read the cells it read before.',
      ]);
      const fourth = read("Reading before the repair", "Log!B4");
      expect(await stuck(log([48_050, 48_045, 48_040, 48_030, 48_020, 48_010], fourth), log(DAYS, fourth))).toHaveLength(1);
      expect(await stuck(log([48_005, ...DAYS], fourth), log(DAYS, fourth))).toHaveLength(1);
      expect(await stuck(log(DAYS.slice(1), fourth), log(DAYS, fourth))).toHaveLength(1);
    });
  });
});
