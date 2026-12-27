// ao check on formulas that give a figure of another row, or none: ranges that begin a row apart, lookups that can find
// nothing and hide it, a total row that adds up percentages or takes their mean, and a word that no row of a list has.
import { afterEach, describe, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const BOLD = { font: { bold: true } };
const PERCENT = { numFmt: "0%" };
/** Code, name, side of the quay, dues, paid, state. */
const PUNTS = [["P7", "Tern", "North", 120, 120, "Paid"], ["P3", "Alder", "South", 95, 0, "Open"], ["P11", "Heron", "North", 140, 70, "Part"], ["P2", "Kelpie", "South", 88, 88, "Paid"], ["P9", "Osprey", "South", 150, 150, "Paid"], ["P5", "Curlew", "North", 60, 0, "Open"]] as const;
const LAST = PUNTS.length + 1;

const punts = (more: (s: XSheet) => void = () => undefined): XSheet => {
  const s = new XSheet("Punts");
  s.line(1, 1, ["Code", "Punt", "Side", "Dues", "Paid", "State"].map((v) => ({ v, s: BOLD })));
  PUNTS.forEach((p, k) => s.line(k + 2, 1, p.map((v) => ({ v }))));
  more(s);
  return s;
};
/** A sheet of rows under these headings. */
const sheet = (name: string, heads: readonly string[], rows: readonly (readonly XCell[])[]): XSheet => {
  const s = new XSheet(name);
  s.line(1, 1, heads.map((v) => ({ v, s: BOLD })));
  rows.forEach((cells, k) => s.line(k + 2, 1, cells));
  return s;
};
async function said(now: readonly XSheet[], what: RegExp): Promise<string[]> {
  const { text } = await runAo(["check", bookFile("Quay.xlsx", now), "--against", bookFile("Quay.xlsx", [punts()])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ") && what.test(l));
}

describe("ranges that begin a row apart", () => {
  const APART = /which begins/u;
  const bills = (f: (row: number) => string): XSheet => sheet("Bills", ["Code", "Punt"], ["P2", "P11", "P5", "P9"].map((v, k) => [{ v }, { f: f(k + 2), v: "Tern" }]));

  it("are named in a lookup, which gives the next row's value", async () => {
    expect(await said([punts(), bills((r) => `INDEX(Punts!$B$2:$B$${LAST},MATCH(A${r},Punts!$A$1:$A$${LAST},0))`)], APART)).toEqual([
      `- sheet "Bills", B2 to B5: they look in A1:A7 of "Punts" and take the value from B2:B7, which begins one row lower: each value is from one row under the row it finds (\`=INDEX(Punts!$B$2:$B$7,MATCH(A2,Punts!$A$1:$A$7,0))\`). Have both ranges begin in the same row and end in the same row.`,
    ]);
    expect(await said([punts(), bills((r) => `INDEX(Punts!B:B,MATCH(A${r},Punts!$A$2:$A$${LAST},0))`)], APART)).toEqual([expect.stringContaining("one row over the row it finds")]);
  });

  it("are named in a sum by a test", async () => {
    const sides = (from: number): XSheet => sheet("Sides", ["Side", "Dues"], ["North", "South"].map((v, k) => [{ v }, { f: `SUMIF(Punts!$C$2:$C$${LAST},A${k + 2},Punts!$D$${from}:$D$${LAST + from - 2})`, v: 300 }]));
    expect(await said([punts(), sides(3)], APART)).toEqual([expect.stringContaining('sheet "Sides", B2 to B3: they pick the rows by C2:C7 of "Punts" and take the figures from D3:D8, which begins one row lower: the figures are from one row under the rows it finds')]);
    expect(await said([punts(), sides(2)], APART)).toEqual([]);
  });

  it("are no fault where labels stand over their values, or a row more is asked for in so many words", async () => {
    const cards = sheet("Cards", ["Card"], ["Tern", "120", "Alder", "95", "Heron", "140"].map((v) => [{ v }]));
    expect(await said([punts(), cards, sheet("Ask", ["Punt", "Dues"], ["Tern", "Alder", "Heron"].map((v, k) => [{ v }, { f: `INDEX(Cards!$B$3:$B$7,MATCH(A${k + 2},Cards!$A$2:$A$6,0))`, v: "120" }]))], APART)).toEqual([]);
    expect(await said([punts(), bills((r) => `INDEX(Punts!$B$1:$B$${LAST},MATCH(A${r},Punts!$A$2:$A$${LAST},0)+1)`)], APART)).toEqual([]);
  });
});

describe("lookups that find nothing and show a 0", () => {
  const NONE = /finds its value/u;
  const ask = (keys: readonly (string | number)[], f: (row: number) => string): XSheet => sheet("Bills", ["Punt", "Dues"], keys.map((v, k) => [{ v }, { f: f(k + 2), v: 0 }]));
  const byFirst = (r: number): string => `IFERROR(VLOOKUP(A${r},Punts!$A$2:$F$${LAST},4,FALSE),0)`;

  it("are named where another column holds what they look for", async () => {
    expect(await said([punts(), ask(["Heron", "Tern", "Osprey"], byFirst)], NONE)).toEqual([
      '- sheet "Bills", B2 to B4: none of these 3 lookups finds its value, and each shows what the formula holds for that (`=IFERROR(VLOOKUP(A2,Punts!$A$2:$F$7,4,FALSE),0)` looks for "Heron", A2): "Heron" and the others stand in column B of "Punts", and it looks in column A of "Punts", which holds "P7". Look in column B: INDEX with MATCH does, or a VLOOKUP whose table begins there.',
    ]);
  });

  it("are named where numbers are looked for among texts", async () => {
    expect(await said([punts(), ask([1, 2, 3], byFirst)], NONE)).toEqual([expect.stringContaining('column A of "Punts" holds texts, "P7" the first, and 1 is a number. Look for the value by which that list names its rows.')]);
    const codes = sheet("Codes", ["No.", "Dues"], [["12", 5], ["13", 6], ["14", 7]].map((r) => r.map((v) => ({ v }))));
    expect(await said([punts(), codes, ask([12, 13, 14], (r) => `IFERROR(INDEX(Codes!$B$2:$B$4,MATCH(A${r},Codes!$A$2:$A$4,0)),"")`)], NONE)).toEqual([expect.stringContaining('12 is a number, and column A of "Codes" holds the text "12".')]);
  });

  it("are no fault where one is found, or where a list of exceptions holds none of them", async () => {
    expect(await said([punts(), ask(["Heron", "Tern", "P9"], byFirst)], NONE)).toEqual([]);
    const spared = sheet("Spared", ["Punt", "Off"], ["Gannet", "Wren", "Teal"].map((v) => [{ v }, { v: 10 }]));
    expect(await said([punts(), spared, ask(["Heron", "Tern", "Osprey"], (r) => `IFERROR(VLOOKUP(A${r},Spared!$A$2:$B$4,2,FALSE),0)`)], NONE)).toEqual([]);
  });
});

describe("percentages in a total row", () => {
  const RATES = /percentages over it/u;
  const paid = (f: string, v: number, label = "Total"): XSheet =>
    punts((s) => {
      s.line(1, 7, [{ v: "Paid of dues", s: BOLD }]);
      PUNTS.forEach(([, , , dues, had], k) => s.line(k + 2, 7, [{ f: `E${k + 2}/D${k + 2}`, v: had / dues, s: PERCENT }]));
      s.line(LAST + 1, 1, [{ v: label, s: BOLD }]);
      s.line(LAST + 1, 4, [{ f: `SUM(D2:D${LAST})`, v: 653 }, { f: `SUM(E2:E${LAST})`, v: 428 }]);
      s.line(LAST + 1, 7, [{ f, v, s: PERCENT }]);
    });

  it("are named where they are added up or put to their mean", async () => {
    expect(await said([paid(`SUM(G2:G${LAST})`, 3.5)], RATES)).toEqual(['- sheet "Punts", G8: it adds up the 6 percentages over it to 350%: each is a share of its own row\'s figure, and they make no sum. Work it out from the totals beside it, `=E8/D8`.']);
    expect(await said([paid(`AVERAGE(G2:G${LAST})`, 3.5 / 6)], RATES)).toEqual([
      '- sheet "Punts", G8: in the row "Total" it gives the mean of the 6 percentages over it, 58%, where the totals beside it make 66%, E8 of D8: a small row counts in it as much as a large one. Write `=E8/D8`, or call it a mean where that is meant.',
    ]);
  });

  it("are no fault as the share of the totals, as a mean that is called one, or as shares of one total", async () => {
    expect(await said([paid(`E${LAST + 1}/D${LAST + 1}`, 428 / 653)], RATES)).toEqual([]);
    expect(await said([paid(`AVERAGE(G2:G${LAST})`, 3.5 / 6, "Mean")], RATES)).toEqual([]);
    const shares = punts((s) => {
      PUNTS.forEach(([, , , dues], k) => s.line(k + 2, 7, [{ f: `D${k + 2}/D$8`, v: dues / 653, s: PERCENT }]));
      s.line(8, 4, [{ f: "SUM(D2:D7)", v: 653 }]);
      s.line(8, 7, [{ f: "SUM(G2:G7)", v: 1, s: PERCENT }]);
    });
    expect(await said([shares], RATES)).toEqual([]);
  });
});

describe("a word that a new summary asks for and no row has", () => {
  const states = (...words: readonly string[]): XSheet => sheet("States", ["State", "Punts"], words.map((v, k) => [{ v }, { f: `COUNTIF(Punts!$F$2:$F$${LAST},A${k + 2})`, v: 1 }]));

  it("is named beside the one the list has", async () => {
    expect(await said([punts(), states("Paid", "Partly", "Open")], /no row/u)).toEqual([
      '- sheet "States", A3: it holds "Partly", which stands in no row of Punts!F2:F7, where sheet "States", B3 looks for it: "Part" stands there, and no formula asks for that. Write the word as the list has it.',
    ]);
  });

  it("is no fault where it is a state that no row is in", async () => {
    expect(await said([punts(), states("Paid", "Part", "Open", "Partly refunded")], /no row/u)).toEqual([]);
    expect(await said([punts(), states("Paid", "Waived", "Open")], /no row/u)).toEqual([]);
  });
});
