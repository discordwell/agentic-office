// ao check on formulas that give a figure of another row, or none: ranges that begin a row apart, lookups that can find
// nothing and hide it, a total row that adds up percentages or takes their mean, a word that no row of a list has, counts
// of what shows nothing, sums over texts, bands without their bound, and whole percents taken for shares.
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

  it("are no fault in one column, where the next entry after the one found is asked for", async () => {
    const next = (from: string): XSheet => punts((s) => s.line(9, 1, [{ v: "Next dues after" }, { v: 90 }, { f: `INDEX(${from}3:${from}7,MATCH(B9,D2:D6,1))`, v: 95 }]));
    expect(await said([next("D")], APART)).toEqual([]);
    expect(await said([next("B")], APART)).toHaveLength(1);
  });

  it("are no fault where the row before the one found ends a range, as in a sum of all that stands above", async () => {
    expect(await said([punts(), bills((r) => `SUM(Punts!$D$1:INDEX(Punts!$D$1:$D$${LAST - 1},MATCH(A${r},Punts!$A$2:$A$${LAST},0)))`)], APART)).toEqual([]);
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

  it("are no fault as parts of a full week, which is the same in every row", async () => {
    const posts = (full: (k: number) => number): XSheet => sheet("Posts", ["Name", "Hours", "Full week", "Post"], [
      ...[37.5, 30, 18.75, 15].map((v, k): XCell[] => [{ v: `Post ${k + 1}` }, { v }, { v: full(k) }, { f: `B${k + 2}/C${k + 2}`, v: v / full(k), s: PERCENT }]),
      [{ v: "Total" }, { f: "SUM(B2:B5)", v: 101.25 }, { v: "" }, { f: "SUM(D2:D5)", v: 2.7, s: PERCENT }],
    ]);
    expect(await said([punts(), posts(() => 37.5)], RATES)).toEqual([]);
    expect(await said([punts(), posts((k) => 37.5 + k)], RATES)).toHaveLength(1);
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

  it("is named by its column where the formula asks a whole one", async () => {
    const whole = sheet("States", ["State", "Punts"], ["Paid", "Partly", "Open"].map((v, k) => [{ v }, { f: `COUNTIF(Punts!F:F,A${k + 2})`, v: 1 }]));
    expect(await said([punts(), whole], /no row/u)).toEqual([expect.stringContaining('it holds "Partly", which stands in no row of column F of "Punts", where')]);
  });

  it("is no fault where the list's drop-down offers it", async () => {
    const offers = (list: string): XSheet => {
      const s = punts();
      s.validations.push({ sqref: `F2:F${LAST}`, type: "list", formula1: list });
      return s;
    };
    expect(await said([offers('"Open,Part,Partly,Paid"'), states("Paid", "Partly", "Open")], /no row/u)).toEqual([]);
    expect(await said([offers('"Open,Part,Paid"'), states("Paid", "Partly", "Open")], /no row/u)).toHaveLength(1);
  });

  it("is no fault where it is a state that no row is in", async () => {
    expect(await said([punts(), states("Paid", "Part", "Open", "Partly refunded")], /no row/u)).toEqual([]);
    expect(await said([punts(), states("Paid", "Waived", "Open")], /no row/u)).toEqual([]);
  });
});

/** The punts with formulas in column G, and one more row under them. */
const withColumn = (head: string, cell: (row: number, dues: number, paid: number) => XCell, under: readonly XCell[] = []): XSheet =>
  punts((s) => {
    s.line(1, 7, [{ v: head, s: BOLD }]);
    PUNTS.forEach(([, , , dues, had], k) => s.line(k + 2, 7, [cell(k + 2, dues, had)]));
    if (under.length > 0) s.line(LAST + 2, 6, under);
  });

describe("a count that takes too much, and a sum that takes too little", () => {
  const COUNTS = /COUNTA counts|a sum leaves texts out/u;
  const reminders = (f: string, v: number): XSheet => withColumn("Reminder", (r, dues, had) => ({ f: `IF(D${r}>E${r},"Send","")`, v: dues > had ? "Send" : "" }), [{ v: "Reminders" }, { f, v }]);

  it("are named: cells that show nothing, a heading, figures given as text", async () => {
    expect(await said([reminders("COUNTA(G2:G7)", 6)], COUNTS)).toEqual([
      '- sheet "Punts", G9: COUNTA counts 3 cells of G2:G7 whose formula shows nothing, G2 the first: 6 where 3 show something. Count what shows: `COUNTIF(G2:G7,"?*")` for words, COUNT for figures.',
    ]);
    expect(await said([punts((s) => s.line(9, 1, [{ v: "Punts" }, { f: "COUNTA(B1:B7)", v: 7 }]))], COUNTS)).toEqual([
      '- sheet "Punts", B9: COUNTA counts the heading "Punt" in B1 too, one more than the list has. Begin the range in the row under the heading, or take 1 off.',
    ]);
    expect(await said([withColumn("Owed", (r, dues, had) => ({ f: `TEXT(D${r}-E${r},"0.00")`, v: (dues - had).toFixed(2) }), [{ v: "In all" }, { f: "SUM(G2:G7)", v: 0 }])], COUNTS)).toEqual([
      '- sheet "Punts", G9: 6 formulas in G2:G7 give a text and no number, "0.00" in G2 the first, and a sum leaves texts out. Have them give numbers, without TEXT(…) or &, and let a number format show them as they are to look.',
    ]);
  });

  it("are no fault where only what shows is counted, the heading is taken off, or numbers are added", async () => {
    expect(await said([reminders('COUNTIF(G2:G7,"?*")', 3)], COUNTS)).toEqual([]);
    expect(await said([punts((s) => s.line(9, 1, [{ v: "Punts" }, { f: "COUNTA(B1:B7)-1", v: 6 }, { f: "COUNTA(B2:B7)", v: 6 }]))], COUNTS)).toEqual([]);
    expect(await said([withColumn("Owed", (r, dues, had) => ({ f: `D${r}-E${r}`, v: dues - had }), [{ v: "In all" }, { f: "SUM(G2:G7)", v: 225 }])], COUNTS)).toEqual([]);
  });
});

describe("bands of figures", () => {
  const BANDS = /never for/u;
  const banded = (f: (row: number) => string): XSheet => withColumn("Band", (r) => ({ f: f(r), v: r === 2 ? "" : "Mid" }));

  it("are named where the bound of two is in neither", async () => {
    expect(await said([banded((r) => `IF(D${r}<80,"Low",IF(AND(D${r}>80,D${r}<120),"Mid",IF(D${r}>120,"High","")))`)], BANDS)).toEqual([
      '- sheet "Punts", G2: D2 holds 120, and the formula asks for under 120 and for over 120 and never for 120 itself: it shows nothing for it (`=IF(D2<80,"Low",IF(AND(D2>80,D2<120),"Mid",IF(D2>120,"High","")))`). Write <= or >= at one of the two, so that 120 has its band.',
    ]);
  });

  it("are no fault where the bound has its band, or where neither up nor down is meant", async () => {
    expect(await said([banded((r) => `IF(D${r}<80,"Low",IF(D${r}<120,"Mid","High"))`)], BANDS)).toEqual([]);
    expect(await said([banded((r) => `IF(D${r}>120,"Over",IF(D${r}<120,"Under","Even"))`)], BANDS)).toEqual([]);
    expect(await said([banded((r) => `IF(E${r}<-50,"No more credit",IF(E${r}<0,"Owes",IF(E${r}>0,"In credit","Settled")))`)], BANDS)).toEqual([]);
  });
});

describe("a whole percent in a cell", () => {
  const WHOLE = /for a share of 1/u;
  const net = (off: XCell, f: (row: number) => string, head = "Discount %"): XSheet =>
    punts((s) => {
      s.line(1, 7, [head, "Net"].map((v) => ({ v, s: BOLD })));
      PUNTS.forEach(([, , , dues], k) => s.line(k + 2, 7, [off, { f: f(k + 2), v: dues }]));
    });
  const byShare = (r: number): string => `D${r}*(1-G${r})`;

  it("is named where a formula takes it for a share", async () => {
    expect(await said([net({ v: 5 }, byShare)], WHOLE)).toEqual([
      '- sheet "Punts", H2 to H7: `=D2*(1-G2)` takes G2 for a share of 1, and it holds 5, a whole number under "Discount %": 5 is 500% there. Divide it by 100 in the formula, or write the column as shares with a percent format, 0.05 for 5%.',
    ]);
  });

  it("is no fault where the formula divides it, where it is a share, or where nothing calls it a percent", async () => {
    expect(await said([net({ v: 5 }, (r) => `D${r}*(1-G${r}/100)`)], WHOLE)).toEqual([]);
    expect(await said([net({ v: 0.05, s: PERCENT }, byShare)], WHOLE)).toEqual([]);
    expect(await said([net({ v: 5 }, byShare, "Weeks")], WHOLE)).toEqual([]);
  });
});

it("names a count of figures over words, and a sum of the two ends of a list", async () => {
  const [NONE, ENDS] = [/COUNT counts numbers/u, /takes the first and the last/u];
  const under = (...fs: readonly string[]): XSheet => punts((s) => fs.forEach((f, k) => s.line(9 + k, 1, [{ v: "In all" }, { f, v: 0 }])));
  expect(await said([under("COUNT(B2:B7)")], NONE)).toEqual(['- sheet "Punts", B9: COUNT counts numbers alone, and B2:B7 holds 6 texts and no number: it comes to 0. Count what is filled, `COUNTA(B2:B7)`.']);
  expect(await said([under("SUM(D2,D7)")], ENDS)).toEqual(['- sheet "Punts", B9: `=SUM(D2,D7)` takes the first and the last figure of the list and none of the 4 between them. Write a colon for the comma, `SUM(D2:D7)`.']);
  expect(await said([under("COUNT(D2:D7)", "COUNTA(B2:B7)", "SUM(D2:D7)", "SUM(D2,D5)", "SUM(D2,E7)", "SUM(D3,D7)")], new RegExp(`${NONE.source}|${ENDS.source}`, "u"))).toEqual([]);
});

it("does not name a word counted under each column where one of them has it", async () => {
  const marks = (absent: boolean): XSheet => sheet("Marks", ["Name", "Knots", "Rules"], [["Ines", 12, 14], ["Tove", 9, absent ? "absent" : 11], ["Per", 15, 10], ["Ann", 11, 13]].map((r) => r.map((v) => ({ v }))));
  const counted = (absent: boolean): XSheet => {
    const s = marks(absent);
    s.line(7, 1, [{ v: "Absent" }, ...["B", "C"].map((c) => ({ f: `COUNTIF(${c}2:${c}5,"absent")`, v: 0 }))]);
    return s;
  };
  expect(await said([punts(), counted(true)], /no row is taken/u)).toEqual([]);
  expect(await said([punts(), counted(false)], /no row is taken/u)).not.toEqual([]);
});

it("does not name a count of days that are all still to come", async () => {
  const NONE = /COUNT counts numbers/u;
  const fixed = (days: readonly string[]): XSheet => punts((s) => {
    s.line(1, 7, [{ v: "Let on", s: BOLD }]);
    days.forEach((v, k) => s.line(k + 2, 7, [{ v }]));
    s.line(9, 1, [{ v: "Days fixed" }, { f: "COUNT(G2:G7)", v: 0 }]);
  });
  expect(await said([fixed(["TBC", "TBC", "To be fixed", "TBC", "TBC", "pending"])], NONE)).toEqual([]);
  expect(await said([fixed(["TBC", "TBC", "in May", "TBC", "TBC", "in June"])], NONE)).toHaveLength(1);
});

it("does not name the mean of a list's two ends where the words beside it or over it are of both", async () => {
  const ENDS = /takes the first and the last/u;
  const mean = (label: string): XSheet => punts((s) => s.line(9, 1, [{ v: label }, { f: "AVERAGE(D2,D7)", v: 90 }]));
  for (const label of ["Average of opening and closing dues", "Mean of Tern and Curlew"]) expect(await said([mean(label)], ENDS)).toEqual([]);
  expect(await said([mean("Average dues")], ENDS)).toEqual([expect.stringContaining("Write a colon for the comma, `AVERAGE(D2:D7)`.")]);
});

it("names words asked for in a column of days, and not in one of words", async () => {
  const DAY = { numFmt: "d mmm yyyy" };
  const months = (col: string): XSheet => sheet("Months", ["Month", "Punts"], ["March", "April", "May"].map((v, k) => [{ v }, { f: `COUNTIF(Punts!$${col}$2:$${col}$${LAST},A${k + 2})`, v: 0 }]));
  const letOn = withColumn("Let on", (r) => ({ v: 47_900 + 9 * r, s: DAY }));
  expect(await said([letOn, months("G")], /no row is taken/u)).toEqual([
    '- sheet "Months", B2 to B4: they ask column G of "Punts" for "March", and that column holds days, 11 Mar 2031 the first: no row is taken (`=COUNTIF(Punts!$G$2:$G$7,A2)`). Ask for the days themselves, with SUMIFS or COUNTIFS from ">="&the first day to "<"&the first day after.',
  ]);
  expect(await said([letOn, months("F")], /no row is taken/u)).toEqual([]);
});
