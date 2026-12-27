// ao check on ranges that are not the list they mean: one that moves down with its formula, one that stops before the
// list's last row; and on small numbers that a date's format shows as days of 1900.
import { afterEach, describe, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const BOLD = { font: { bold: true } };
const DAY = { numFmt: "d mmm yyyy" };
const NAMES = ["Tern", "Alder", "Heron", "Kelpie", "Osprey", "Curlew", "Teal", "Wren"];
const SIDES = ["North", "South", "North", "South", "South", "North", "East", "North"];
const DUES = [120, 95, 140, 88, 150, 60, 75, 110];
const LAST = NAMES.length + 1;

/** A sheet of eight punts with their side, dues and the day they were let; `more` in the columns after those. */
const punts = (heads: readonly string[] = [], more: (row: number) => readonly XCell[] = () => []): XSheet => {
  const s = new XSheet("Punts");
  s.line(1, 1, ["Punt", "Side", "Dues", "Let on", ...heads].map((v) => ({ v, s: BOLD })));
  NAMES.forEach((name, k) => s.line(k + 2, 1, [{ v: name }, { v: SIDES[k] ?? "" }, { v: DUES[k] ?? 0 }, { v: 47_900 + 9 * k, s: DAY }, ...more(k + 2)]));
  return s;
};
const sides = (f: (row: number) => string): XSheet => {
  const s = new XSheet("Sides");
  s.line(1, 1, ["Side", "Dues"].map((v) => ({ v, s: BOLD })));
  ["North", "South", "East"].forEach((v, k) => s.line(k + 2, 1, [{ v }, { f: f(k + 2), v: 100 }]));
  return s;
};
async function said(now: readonly XSheet[], what: RegExp): Promise<string[]> {
  const { text } = await runAo(["check", bookFile("Quay.xlsx", now), "--against", bookFile("Quay.xlsx", [punts()])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ") && what.test(l));
}

describe("a range that moves down with its formula", () => {
  const MOVES = /moves down with the row/u;

  it("is named where the first formula reads the whole list", async () => {
    expect(await said([punts(["Rank"], (r) => [{ f: `RANK(C${r},C${r}:C${r + 7})`, v: 1 }])], MOVES)).toEqual([
      '- sheet "Punts", E2 to E9: their range moves down with the row: E2 reads C2:C9, the whole list, and E9 reads C9:C16, of which the list has 1 (`=RANK(C2,C2:C9)`). Hold the rows with $, C$2:C$9, in every one.',
    ]);
  });

  it("is no fault where $ holds it, or where each reads the last few rows", async () => {
    expect(await said([punts(["Rank"], (r) => [{ f: `RANK(C${r},C$2:C$9)`, v: 1 }])], MOVES)).toEqual([]);
    expect(await said([punts(["Four on"], (r) => (r > 5 ? [] : [{ f: `AVERAGE(C${r}:C${r + 3})`, v: 100 }]))], MOVES)).toEqual([]);
  });

  it("is named where its start alone moves, in a rank and in the days off of a count of working days, and not in a sum of what is still to come", async () => {
    expect(await said([punts(["Rank"], (r) => [{ f: `RANK(C${r},C${r}:C$9)`, v: 1 }])], MOVES)).toEqual([
      '- sheet "Punts", E2 to E9: the start of their range moves down with the row: E2 reads C2:C9, the whole list, and E4 reads C4:C9, so that each row leaves out one more (`=RANK(C2,C2:C$9)`). Hold the rows with $, C$2:C$9, in every one.',
    ]);
    const off = (r: number): readonly XCell[] => [{ f: `NETWORKDAYS(D${r},D${r}+20,G${r}:G${r + 3})`, v: 14 }, { v: "" }, ...(r < 6 ? [{ v: 47_901 + r, s: DAY }] : [])];
    expect(await said([punts(["Working days", "", "Days off"], off)], MOVES)).toHaveLength(1);
    expect(await said([punts(["Still to come"], (r) => [{ f: `SUM(C${r}:C$9)`, v: 838 }])], MOVES)).toEqual([]);
  });

  it("is no fault of totals that stand under one block after another", async () => {
    const s = new XSheet("Weeks");
    s.line(1, 1, ["Day", "Boats"].map((v) => ({ v, s: BOLD })));
    for (let week = 0; week < 5; week++) {
      for (let day = 0; day < 5; day++) s.line(2 + week * 7 + day, 1, [{ v: `Day ${week * 5 + day + 1}` }, { v: 3 + day }]);
      s.line(7 + week * 7, 1, [{ v: "In all" }, { f: `SUM(B${2 + week * 7}:B${6 + week * 7})`, v: 25 }]);
    }
    expect(await said([punts(), s], MOVES)).toEqual([]);
  });
});

describe("a range that stops before its list does", () => {
  const STOPS = /that list goes on/u;
  const until = (last: number) => (r: number): string => `SUMIF(Punts!$B$2:$B$${last},A${r},Punts!$C$2:$C$${last})`;

  it("is named with the rows it leaves out", async () => {
    expect(await said([punts(), sides(until(7))], STOPS)).toEqual([
      '- sheet "Sides", B2 to B4: they go through B2:B7 of "Punts", and that list goes on to row 9: rows 8 to 9 are in none of their figures. Have each range end at row 9.',
    ]);
    expect(await said([punts(), sides(until(LAST))], STOPS)).toEqual([]);
  });

  it("is no fault of a running count or sum with a condition typed in, or of one of what is still to come, with $ or without", async () => {
    const north = '"North"';
    const running: readonly ((r: number) => string)[] = [
      (r) => `COUNTIFS($B$2:$B${r},${north})`,
      (r) => `COUNTIFS(B2:B${r},${north})`,
      (r) => `IF(B${r}=${north},SUMIFS($C$2:$C${r},$B$2:$B${r},${north}),0)`,
      (r) => `AVERAGEIFS(C2:C${r},B2:B${r},${north})`,
      (r) => `COUNTIFS($B${r}:$B$${LAST},${north})`,
    ];
    for (const f of running) expect(await said([punts(["So far"], (r) => [{ f: f(r), v: 1 }])], STOPS)).toEqual([]);
    // Two that end on the same row stop short.
    const some = punts(["Of its side", "Dues of it"], () => [{ f: `COUNTIFS(B$2:B$7,${north})`, v: 3 }, { f: `SUMIFS(C$2:C$7,B$2:B$7,${north})`, v: 410 }]);
    expect(await said([some], STOPS)).toHaveLength(1);
  });

  it("is no fault where another formula reads the rest, or where a note stands under the list", async () => {
    const halves = new XSheet("Halves");
    [[2, 5], [6, 9]].forEach(([from, to], k) => halves.line(k + 1, 1, [{ v: `Half ${k + 1}` }, { f: `COUNTIF(Punts!$B$${from}:$B$${to},"North")`, v: 2 }]));
    expect(await said([punts(), halves], STOPS)).toEqual([]);
    const noted = punts();
    for (let r = 1; r < LAST + 4; r++) noted.line(r, 7, [{ v: `Post ${r}` }, { v: "Green" }]);
    noted.put(LAST + 1, 2, { v: "Sides as painted on the posts." });
    expect(await said([noted, sides(until(LAST))], STOPS)).toEqual([]);
  });

  it("is no fault where its heading, its label or its sheet is of the first rows alone, or where the list goes on into another year", async () => {
    const part = (name: string, head: string, label: string, last = 7): XSheet => {
      const s = new XSheet(name);
      s.line(1, 1, [{ v: "Side", s: BOLD }, { v: head, s: BOLD }]);
      s.line(2, 1, [{ v: label }, { f: `COUNTIF(Punts!$B$2:$B$${last},"North")`, v: 3 }]);
      return s;
    };
    for (const s of [part("First six", "Punts", "North"), part("Sides", "Among the first six", "North"), part("Sides", "Punts", "North, January to March")]) expect(await said([punts(), s], STOPS)).toEqual([]);
    expect(await said([punts(), part("Sides", "Punts", "North")], STOPS)).toHaveLength(1);
    // Paid nine days apart, those in rows 2 to 6 in 2031 and the others in 2032.
    const paid = new XSheet("Punts");
    paid.line(1, 1, ["Punt", "Side", "Dues", "Paid on"].map((v) => ({ v, s: BOLD })));
    NAMES.forEach((name, k) => paid.line(k + 2, 1, [{ v: name }, { v: SIDES[k] ?? "" }, { v: DUES[k] ?? 0 }, { v: 48_173 + 9 * k, s: DAY }]));
    expect(await said([paid, part("Sides", "Punts", "North", 6)], STOPS)).toEqual([]);
    expect(await said([paid, part("Sides", "Punts", "North", 7)], STOPS)).toHaveLength(1);
  });

  describe("where the last row was left out on purpose", () => {
    const YARDS = ["Tern Yard", "Alder Yard", "Heron Yard"];
    /** What each yard asks, one yard more in `more`; under the list the cheapest of all but the last, which has no slip. */
    const yards = (more: readonly string[], left: XCell | null): XSheet => {
      const s = new XSheet("Yards");
      s.line(1, 1, ["Yard", "Mooring", "Slip", "In all"].map((v) => ({ v, s: BOLD })));
      const names = [...YARDS, ...more];
      names.forEach((v, k) => s.line(k + 2, 1, [{ v }, { v: 300 + 10 * k }, { v: 40 + k }, { f: `B${k + 2}+C${k + 2}`, v: 340 + 11 * k }]));
      const end = names.length + 1;
      s.line(end + 1, 1, [{ v: "Kelpie Yard" }, { v: 290 }, left ?? { v: 0 }, { f: `SUM(B${end + 1}:C${end + 1})`, v: 290 }]);
      s.line(end + 3, 1, [{ v: "Cheapest with a slip" }, { f: `INDEX(A2:A${end},MATCH(MIN(D2:D${end}),D2:D${end},0))`, v: "Tern Yard" }]);
      return s;
    };
    const lines = async (now: XSheet, was: XSheet): Promise<string[]> => {
      const { text } = await runAo(["check", bookFile("Yards.xlsx", [now]), "--against", bookFile("Yards.xlsx", [was])], { PATH: "" });
      return text.split("\n").filter((l) => STOPS.test(l));
    };

    it("is no fault of a row put in over it, where the formula of the old file stopped above it too", async () => {
      expect(await lines(yards(["Osprey Yard"], null), yards([], null))).toEqual([]);
      // One that the old file has not is named.
      expect(await lines(yards(["Osprey Yard"], null), punts())).toHaveLength(1);
    });

    it("is no fault of a new formula either, where that row has a remark in place of a figure", async () => {
      expect(await lines(yards(["Osprey Yard"], { v: "no slip" }), punts())).toEqual([]);
    });
  });
});

describe("a small number under a date's format", () => {
  const SHOWN = /shows that as/u;

  it("is named as the day of 1900 that it shows", async () => {
    expect(await said([punts(["Days let"], (r) => [{ f: `DATE(2031,7,1)-D${r}`, v: 130 - 9 * (r - 2), s: DAY }])], SHOWN)).toEqual([
      '- sheet "Punts", E2 to E9: the formula comes to 130, and the format "d mmm yyyy" shows that as the day "9 May 1900" (E2: `=DATE(2031,7,1)-D2`). Give the cells a number\'s format, or have the formula give a day.',
    ]);
  });

  it("is named where the cell it reads is empty, and not where nothing shows", async () => {
    const next = punts(["Back on", "Free on"], (r) => (r === 4 ? [{ v: "" }, { f: "E4+2", v: 2, s: DAY }] : [{ v: 47_950, s: DAY }, { f: `E${r}+2`, v: 47_952, s: DAY }]));
    expect(await said([next], SHOWN)).toEqual([
      '- sheet "Punts", F4: the formula comes to 2, as it reads an empty cell, and the date\'s format shows that as "2 Jan 1900" (F4: `=E4+2`). Have it give "" where the cell it reads is empty.',
    ]);
    const none = punts(["Back on"], (r) => [{ f: `IF(C${r}>100,D${r}+30,0)`, v: (DUES[r - 2] ?? 0) > 100 ? 47_930 + 9 * (r - 2) : 0, s: { numFmt: "d mmm yyyy;;" } }]);
    expect(await said([none], SHOWN)).toEqual([]);
  });
});
