// ao check on formulas of a workbook that give a figure which looks right and is of something else: another column than
// the heading over them names, a count that takes in the list's total, a percent multiplied as a whole number.
import { afterEach, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { isSure } from "./check/turn-end.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const BOLD = { font: { bold: true } };
const PUNTS = [["Tern", 4, 35], ["Alder", 9, 40], ["Heron", 2, 55], ["Kelpie", 7, 30], ["Osprey", 5, 60]] as const;
const SUM = PUNTS.reduce((all, [, days, rate]) => all + days * rate, 0);

/** Sheet "Hire", a list of punts with its total in row 7, `more` rows under it, and the sheets of `others`. */
function hire(more: readonly (readonly XCell[])[] = [], others: readonly XSheet[] = []): string {
  const s = new XSheet("Hire");
  s.line(1, 1, ["Punt", "Days", "Rate", "Due"].map((v) => ({ v, s: BOLD })));
  PUNTS.forEach(([name, days, rate], k) => s.line(k + 2, 1, [{ v: name }, { v: days }, { v: rate }, { f: `B${k + 2}*C${k + 2}`, v: days * rate }]));
  s.line(7, 1, [{ v: "In all", s: BOLD }, { f: "SUM(B2:B6)", v: 27 }, { v: "" }, { f: "SUM(D2:D6)", v: SUM, s: BOLD }]);
  more.forEach((cells, k) => s.line(9 + k, 1, cells));
  return bookFile("Hire.xlsx", [s, ...others]);
}
/** Sheet "By punt", whose second column is headed `head` and holds `read` of each row. */
function byPunt(head: string, read: (row: number) => string): XSheet {
  const s = new XSheet("By punt");
  s.line(1, 1, ["Punt", head].map((v) => ({ v, s: BOLD })));
  PUNTS.forEach(([v], k) => s.line(k + 2, 1, [{ f: `Hire!A${k + 2}`, v }, { f: read(k + 2), v: 1 }]));
  return s;
}
async function said(now: string, old = hire()): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ") && /under the heading|too, which is the sum|for one of the figures|multiplies by/u.test(l));
}

it("names a column that reads another than its heading says, by a cell and by a lookup", async () => {
  expect(await said(hire([], [byPunt("Due", (r) => `Hire!C${r}`)]))).toEqual([
    '- sheet "By punt", B2 to B6: under the heading "Due" they read column C of "Hire", "Rate" (B2: `=Hire!C2`), where column D is "Due". Read column D, or give the column the heading of what it reads.',
  ]);
  expect(await said(hire([], [byPunt("Due", (r) => `VLOOKUP(A${r},Hire!$A$2:$D$6,3,FALSE)`)]))).toEqual([expect.stringContaining('they read column C of "Hire", "Rate"')]);
});

it("says nothing of a heading that is the last word of the one it reads, and names it for another", async () => {
  const offer = (head: string, col: number): XSheet[] => {
    const [prices, s] = [new XSheet("Prices"), new XSheet("Offer")];
    prices.line(1, 1, ["Article", "Price", "Trade price", "In a box"].map((v) => ({ v, s: BOLD })));
    PUNTS.forEach(([v, days, rate], k) => prices.line(k + 2, 1, [{ v }, { v: rate }, { v: rate - 9 }, { v: days }]));
    s.line(1, 1, ["Article", head].map((v) => ({ v, s: BOLD })));
    PUNTS.slice(1, 4).forEach(([v], k) => s.line(k + 2, 1, [{ v }, { f: `VLOOKUP(A${k + 2},Prices!$A$2:$D$6,${col},FALSE)`, v: 31 }]));
    return [prices, s];
  };
  expect(await said(hire([], offer("Price", 3)))).toEqual([]);
  expect(await said(hire([], offer("Price", 4)))).toEqual([expect.stringContaining('under the heading "Price" they read column D of "Prices", "In a box"')]);
  expect(await said(hire([], offer("Trade price", 2)))).toEqual([expect.stringContaining('under the heading "Trade price" they read column B of "Prices", "Price"')]);
});

it("names a count and a rank that take the total for one of the rows", async () => {
  expect(await said(hire([[{ v: "Punts over 200" }, { v: "" }, { v: "" }, { f: 'COUNTIF(D2:D7,">200")', v: 5 }]]))).toEqual([
    '- sheet "Hire", D9: `=COUNTIF(D2:D7,">200")` counts D7 too, which is the sum of D2:D6. Leave the total out of its range.',
  ]);
  expect(await said(hire([[{ v: "The dearest" }, { f: "INDEX(A2:A7,MATCH(MAX(D2:D7),D2:D7,0))", v: "In all" }]]))).toEqual([expect.stringContaining("takes D7 for one of the figures, which is the sum of D2:D6")]);
});

it("names a percent that is multiplied as a whole number", async () => {
  expect(await said(hire([[{ v: "Quay dues at 20%" }, { v: "" }, { v: "" }, { f: "D7*20", v: SUM * 20 }]]))).toEqual([
    '- sheet "Hire", D9: `=D7*20` multiplies by 20, where "Quay dues at 20%" says 20%: the result is a hundred times too large. Write 20% there, or 0.2.',
  ]);
});

it("says nothing where each is right", async () => {
  expect(await said(hire([], [byPunt("Due", (r) => `Hire!D${r}`)]))).toEqual([]);
  // A heading of its own, and one that says how and not of what.
  expect(await said(hire([], [byPunt("Pounds a day", (r) => `Hire!C${r}`)]))).toEqual([]);
  expect(await said(hire([[{ v: "Punts under 200" }, { f: 'COUNTIF(D2:D7,"<200")', v: 2 }]]))).toEqual([]);
  expect(await said(hire([[{ v: "Quay dues at 20%" }, { f: "D7*20/100", v: SUM / 5 }]]))).toEqual([]);
  // A share of 0.85 gives 17 points of the 20.
  expect(await said(hire([[{ v: "Share" }, { v: 0.85 }], [{ v: "Points for coming, 20%" }, { f: "B9*20", v: 17 }]]))).toEqual([]);
});

it("says nothing of a column whose namesake in the list is filled from the new sheet itself", async () => {
  /** "Hire" with a column "Due" that brings back what the new sheet has reckoned. */
  const filled = (back: boolean): string => {
    const s = new XSheet("Hire");
    s.line(1, 1, ["Punt", "Days", "Next rate", "Due"].map((v) => ({ v, s: BOLD })));
    PUNTS.forEach(([name, days, rate], k) => s.line(k + 2, 1, [{ v: name }, { v: days }, { v: rate }, back ? { f: `'By punt'!B${k + 2}`, v: rate } : { f: `B${k + 2}*C${k + 2}`, v: days * rate }]));
    return bookFile("Hire.xlsx", [s, byPunt("Due", (r) => `VLOOKUP(A${r},Hire!$A$2:$D$6,3,FALSE)`)]);
  };
  expect(await said(filled(false))).toHaveLength(1);
  expect(await said(filled(true))).toEqual([]);
});

it("holds a stronger model's turn for them, as the figures are wrong", () => {
  expect(["other column Punts Due Boats Rate", "total among Counts COUNTIF Hire D", "percent times Hire 20"].map((key) => isSure({ key, rank: 1 }))).toEqual([true, true, true]);
});
