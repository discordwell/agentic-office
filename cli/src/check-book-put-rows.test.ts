// ao check on rows that a change put under a list of a workbook: in another look than the list's rows, left out of the
// list's chart or input rule, or under its total. Each, put right as the line says, leaves nothing to say.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { editedPart } from "./testing/book-part.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const EUROS = { numFmt: "#,##0.00", border: "thin" } as const;
const WORDS = { border: "thin" } as const;
const HIVES = ["Orchard", "Mill", "Chapel", "Weir", "Quarry"];

interface Made {
  readonly rows?: number;
  /** The first row, from 0, whose cells have no look. */
  readonly bare?: number;
  /** How many rows the total stands after. */
  readonly total?: number;
  readonly more?: (s: XSheet) => void;
  /** What the name "Prices" stands for. */
  readonly prices?: string;
  /** That name is hidden, as one a query keeps for its own use. */
  readonly hidden?: boolean;
}

/** Sheet "Honey": a hive a row from row 2, with its jars, what one costs and what they came to. */
function book({ rows = 5, bare = rows, total, more, prices, hidden = false }: Made = {}): string {
  const s = new XSheet("Honey");
  s.cols.push({ min: 1, max: 5, width: 16 });
  s.line(1, 1, ["Hive", "Jars", "Price", "Came to"].map((v) => ({ v })));
  let row = 2;
  for (let k = 0; k < rows; k++, row++) {
    const cells: XCell[] = [
      { v: HIVES[k] ?? `Meadow ${k}`, s: WORDS },
      { v: 1200 + 40 * k, s: EUROS },
      { v: 6.5 + k, s: EUROS },
      { f: `B${row}*C${row}`, v: (1200 + 40 * k) * (6.5 + k), s: EUROS },
    ];
    s.line(row, 1, k < bare ? cells : cells.map(({ s: _, ...c }) => c));
    if (total === k + 1) s.line(++row, 1, [{ v: "Total" }, null, null, { f: `SUM(D2:D${row - 1})`, v: 1 }]);
  }
  more?.(s);
  return bookFile("Honey.xlsx", [s], prices === undefined ? [] : [{ name: "Prices", formula: prices, hidden }]);
}

async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it("names once the new rows of a list without the look of its others, with what a figure shows and would show", async () => {
  expect(await said(book({ rows: 7, bare: 5 }), book())).toEqual([
    '- sheet "Honey", rows 7 to 8: new in the list and not in the look of its other rows: their cells have no lines round them; B7 shows "1400" and would show "1,400.00" in the format of its column. Give their cells the look of those of row 6, column by column (openpyxl: new._style = copy(old._style)).',
  ]);
  expect(await said(book({ rows: 7 }), book())).toEqual([]);
});

/** The book protected, with the first three cells of rows 2 to `last` left open to type in. */
function closed(file: string, last: number): string {
  let styles = 0;
  const open = (xf: string): string => (xf.endsWith("/>") ? xf.replace("/>", ' applyProtection="1"><protection locked="0"/></xf>') : xf.replace("</xf>", '<protection locked="0"/></xf>'));
  const more = (xml: string): string =>
    xml.replace(/<cellXfs count="(\d+)">(.*?)<\/cellXfs>/su, (_, n: string, xfs: string) => {
      styles = Number(n);
      return `<cellXfs count="${styles * 2}">${xfs}${[...xfs.matchAll(/<xf [^>]*?(?:\/>|>.*?<\/xf>)/gsu)].map(([xf]) => open(xf)).join("")}</cellXfs>`;
    });
  const styled = editedPart(new Uint8Array(readFileSync(file)), "xl/styles.xml", more);
  const cells = (xml: string): string =>
    xml
      .replace(/<c r="[A-C](\d+)"(?: s="(\d+)")?/gu, (c, row: string, xf = "0") => (Number(row) < 2 || Number(row) > last ? c : `${c.replace(/ s="\d+"/u, "")} s="${Number(xf) + styles}"`))
      .replace("</sheetData>", '</sheetData><sheetProtection sheet="1"/>');
  writeFileSync(file, editedPart(styled, "xl/worksheets/sheet1.xml", cells));
  return file;
}

it("names the locked cells of a new row on a protected sheet whose other rows are open there", async () => {
  const old = closed(book(), 6);
  expect(await said(closed(book({ rows: 6 }), 6), old)).toEqual([
    '- sheet "Honey", row 7: nobody can type in A7 to C7: the sheet is protected, and those cells are locked, where the list\'s other rows are open there. Give its cells the style of those of row 6, column by column (openpyxl: new._style = copy(old._style)).',
  ]);
  expect((await said(closed(book({ rows: 6, bare: 5 }), 6), old)).join("\n")).toContain('in the format of its column; and nobody can type in A7 to C7: the sheet is protected');
  expect(await said(closed(book({ rows: 6 }), 7), old)).toEqual([]);
});

it("names several rules of one kind that end above a list's new row in one, and counts those past the fourth", async () => {
  const set = (...on: readonly string[]) => (s: XSheet): void => on.forEach((sqref) => s.validations.push({ sqref, type: "decimal", formula1: "0", formula2: "100" }));
  const found = async (...on: readonly string[]): Promise<string[]> => said(book({ rows: 6, more: set(...on) }), book({ more: set(...on) }));
  expect(await found("B2:B6", "C2:C6")).toEqual(['- sheet "Honey", row 7: new in the list, and the input rules of B2:B6 and C2:C6 still end right above it. Set the input rules on B2:B7 and C2:C7.']);
  expect(await found("B2:B6", "C2:C6", "D2:D6", "B3:C6", "C3:D6", "B4:D6")).toEqual([
    '- sheet "Honey", row 7: new in the list, and the input rules of B2:B6, C2:C6, D2:D6, B3:C6 and 2 more still end right above it. Set the input rules on B2:B7, C2:C7, D2:D7, B3:C7, and the other 2 down to row 7 as well.',
  ]);
});

it("names the chart and the input rule that end above a list's new row, with their new ranges", async () => {
  const set = (to: number) => (s: XSheet): void => {
    s.chart = {
      ...{ title: "Jars", from: [6, 0], to: [12, 14], cache: [{ cat: HIVES, val: HIVES.map(() => 1) }] },
      series: [{ name: "Honey!$B$1", cat: `Honey!$A$2:$A$${to}`, val: `Honey!$B$2:$B$${to}` }],
    };
    s.validations.push({ sqref: `C2:C${to}`, type: "decimal", formula1: "0", formula2: "100" });
  };
  const old = book({ more: set(6) });
  expect(await said(book({ rows: 6, more: set(6) }), old)).toEqual([
    '- sheet "Honey", row 7: new in the list, and chart 1 "Jars" and the input rule of C2:C6 still end right above it. Have chart 1 "Jars" read Honey!B2:B7 and Honey!A2:A7 and set the input rule on C2:C7.',
  ]);
  expect(await said(book({ rows: 6, more: set(7) }), old)).toEqual([]);
});

it("leaves a chart and a name of one year to its months when those of the next come under them", async () => {
  /** Hires a month from January 2031 on, with a chart and a name for those of the first `first` months. */
  const months = (n: number, title: string, name: string, first = 10): string => {
    const s = new XSheet("Hires");
    s.cols.push({ min: 1, max: 2, width: 16 });
    s.line(1, 1, [{ v: "Month" }, { v: "Hires" }]);
    for (let k = 0; k < n; k++) s.line(k + 2, 1, [{ v: 47_849 + Math.round(k * 30.44), s: { numFmt: "mmm yyyy" } }, { v: 40 + k }]);
    s.chart = { title, from: [6, 0], to: [12, 14], cache: [{ cat: [], val: [] }], series: [{ name: "Hires!$B$1", cat: `Hires!$A$2:$A$${first + 1}`, val: `Hires!$B$2:$B$${first + 1}` }] };
    return bookFile("Hires.xlsx", [s], [{ name, formula: `Hires!$B$2:$B$${first + 1}` }]);
  };
  const ends = async (now: string, old: string): Promise<string[]> => (await said(now, old)).filter((l) => l.includes("still end"));
  const [title, name] = ["Hires by month, 2031", "Hires2031"];
  expect(await ends(months(14, title, name, 12), months(12, title, name, 12))).toEqual([]);
  expect(await ends(months(12, title, name), months(10, title, name))).toEqual([expect.stringContaining('chart 1 "Hires by month, 2031" and the name "Hires2031" (B2:B11) still end right above them')]);
  expect(await ends(months(14, "Hires by month", "Months", 12), months(12, "Hires by month", "Months", 12))).toHaveLength(1);
});

it("names a colour rule that ends above a list's new row, with the range in its formula that ends there too", async () => {
  const rule = (to: number, of = to) => (s: XSheet): void => void s.conditional.push({ sqref: `A2:D${to}`, formula: `$D2=MAX($D$2:$D$${of})`, dxf: "good" });
  const old = book({ more: rule(6) });
  expect(await said(book({ rows: 6, more: rule(6) }), old)).toEqual([
    '- sheet "Honey", row 7: new in the list, and the colour rule of A2:D6 still ends right above it. Set the colour rule on A2:D7, with $D$2:$D$7 in its formula.',
  ]);
  expect(await said(book({ rows: 6, more: rule(7) }), old)).toEqual([]);
  // A formula that reads fewer rows than the list has keeps them.
  expect(await said(book({ rows: 6, more: rule(6, 4) }), book({ more: rule(6, 4) }))).toEqual([expect.stringMatching(/Set the colour rule on A2:D7\.$/u)]);
});

it("names a name that stands for the list down to its old last row, and no rule that has the new rows in a range of its own", async () => {
  const rule = (sqref: string) => (s: XSheet): void => void s.validations.push({ sqref, type: "decimal", formula1: "0", formula2: "100" });
  const old = book({ more: rule("C2:C6"), prices: "Honey!$C$2:$C$6" });
  expect(await said(book({ rows: 7, more: rule("C2:C6 C7:C8"), prices: "Honey!$C$2:$C$6" }), old)).toEqual([
    '- sheet "Honey", rows 7 to 8: new in the list, and the name "Prices" (C2:C6) still ends right above them. Have the name "Prices" stand for Honey!$C$2:$C$8.',
  ]);
  expect(await said(book({ rows: 7, more: rule("C2:C8"), prices: "Honey!$C$2:$C$8" }), old)).toEqual([]);
});

it("says nothing of a hidden name that ends above the new rows, as nobody finds it in Excel's list of names", async () => {
  const kept = (rows: number): string => book({ rows, prices: "Honey!$C$2:$C$6", hidden: true });
  expect(await said(kept(7), kept(5))).toEqual([]);
});

it("names rows of a list put under its total, and no note or second list there", async () => {
  const old = book({ total: 5 });
  expect(await said(book({ rows: 7, total: 5 }), old)).toEqual([
    `- sheet "Honey", rows 8 to 9: rows like the list's own under its total in row 7, which does not count them. Put them above the total and have it count them, or say in your reply why they stand under it.`,
  ]);
  const second = (s: XSheet): void => s.line(10, 1, [{ v: "Total of the meadows" }, null, null, { f: "SUM(D8:D9)", v: 1 }]);
  expect(await said(book({ rows: 7, total: 5, more: second }), old)).toEqual([]);
  const note = (s: XSheet): void => s.line(8, 1, [{ v: "Of it sold at the gate" }, null, null, { v: 900, s: EUROS }]);
  expect(await said(book({ total: 5, more: note }), old)).toEqual([]);
});

it("says nothing of a row that the total is held against, right under it or further down, unless the list has such rows itself", async () => {
  const old = book({ total: 5 });
  const under = (label: string, row: number) => (s: XSheet): void => s.line(row, 1, [{ v: label, s: WORDS }, { v: 5900, s: EUROS }, { v: 7, s: EUROS }, { v: 41_300, s: EUROS }]);
  const named = async (label: string, row: number, was = old): Promise<string[]> => (await said(book({ total: 5, more: under(label, row) }), was)).filter((l) => /under its total|like the rows of/u.test(l));
  for (const label of ["Last year", "Budget", "All in 2030", "Days open"]) for (const row of [8, 11]) expect(await named(label, row)).toEqual([]);
  expect(await named("Hedge", 8)).toEqual([expect.stringContaining("a row like the list's own under its total in row 7")]);
  expect(await named("Hedge", 11)).toEqual([expect.stringContaining("new and like the rows of the list that ends in row 6, with 3 empty rows between them")]);
  const years = (more: (s: XSheet) => void = () => undefined): string => book({ total: 5, more: (s) => { [2026, 2027, 2028, 2029, 2030].forEach((v, k) => s.put(k + 2, 1, { v: `Year ${v}`, s: WORDS })); more(s); } });
  expect((await said(years(under("Year 2031", 8)), years())).filter((l) => l.includes("under its total"))).toHaveLength(1);
});

it("says nothing of a row under the total of a whole of which the list shows the largest parts, and names one under the list's own typed sum", async () => {
  const largest = (all: readonly [number, number], more = false): string => {
    const s = new XSheet("Honey");
    const rows = [["Hill", 410, 455], ["Mill", 380, 372], ["Quay", 255, 290], ["Weir", 190, 203], ["Total", ...all], ...(more ? [["Yards by the river", 445, 493]] : [])];
    s.cols.push({ min: 1, max: 1, width: 24 });
    [["Yard", "2030", "2031"], ...rows].forEach((r, k) => s.line(k + 1, 1, r.map((v) => ({ v }))));
    return bookFile("Honey.xlsx", [s]);
  };
  const [whole, own] = [[2100, 2244], [1235, 1320]] as const;
  expect(await said(largest(whole, true), largest(whole))).toEqual([]);
  expect(await said(largest(own, true), largest(own))).toEqual([expect.stringMatching(/^- sheet "Honey", row 7: a row like the list's own under its total in row 6, which does not count it\./u)]);
});

it("names new rows that stand hidden in the list, and none where a filter or a folded group hides its rows", async () => {
  const hiding = (rows: number, hidden: readonly number[], filter = ""): string => {
    const file = book({ rows });
    const xml = (x: string): string => x.replace(/<row r="(\d+)"/gu, (row, r: string) => (hidden.includes(Number(r)) ? `${row} hidden="1"` : row)).replace("</sheetData>", `</sheetData>${filter}`);
    writeFileSync(file, editedPart(new Uint8Array(readFileSync(file)), "xl/worksheets/sheet1.xml", xml));
    return file;
  };
  const named = async (now: string, old: string): Promise<string[]> => (await said(now, old)).filter((l) => l.includes("hidden"));
  expect(await named(hiding(7, [7, 8]), book())).toEqual([
    '- sheet "Honey", rows 7 and 8: new in the list and hidden: nobody who opens the sheet sees them. Show them (openpyxl: sheet.row_dimensions[row].hidden = False).',
  ]);
  expect(await named(hiding(7, [8]), book())).toEqual(['- sheet "Honey", row 8: new in the list and hidden: nobody who opens the sheet sees it. Show it (openpyxl: sheet.row_dimensions[8].hidden = False).']);
  expect(await named(hiding(7, [4, 5, 6, 7, 8]), hiding(5, [4, 5, 6]))).toEqual([]);
  expect(await named(hiding(7, [2, 8], '<autoFilter ref="A1:D8"/>'), hiding(5, [2], '<autoFilter ref="A1:D6"/>'))).toEqual([]);
});

/** Sheet "Loads": a table of loads with each one's share of all, in E, and beside it, after an empty column, a list of `places`. */
function loads(places: readonly string[], years: readonly number[] = []): string {
  const s = new XSheet("Loads");
  s.cols.push({ min: 1, max: 8, width: 16 });
  s.line(1, 1, [{ v: "Load" }, ...(years.length === 0 ? [{ v: "Tonnes" }, { v: "Share" }] : years.map((v) => ({ v })))]);
  ["Gravel", "Rope", "Coal", "Salt"].forEach((load, k) => s.line(k + 2, 1, [{ v: load }, ...(years.length === 0 ? [{ v: 10 + k }, { f: `B${k + 2}/SUM($B$2:$B$5)`, v: 0.2 }] : years.map((y) => ({ v: y - 2000 + 7 * k })))]));
  if (years.length === 0) s.line(7, 1, [{ v: "Weighed on the jetty" }]);
  places.forEach((p, k) => s.put(k + 2, 5, { v: `Place ${p}` }));
  const all = new XSheet("Year");
  all.line(1, 1, [{ v: "Salt" }, { f: years.length === 0 ? 'SUMIF(Loads!$A$2:$A$5,"Salt",Loads!$B$2:$B$5)' : "SUM(Loads!D2:D3)/SUM(Loads!D4:D5)", v: 1 }]);
  return bookFile("Loads.xlsx", [s, all]);
}
const read = async (now: string, old: string): Promise<string[]> => {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => /total|leaves? (?:it|them) out|read other cells/u.test(l));
};

it("knows the rows of a table by its own words where a list beside it moved down", async () => {
  const PLACES = ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J"];
  expect(await read(loads(["new", ...PLACES]), loads(PLACES))).toEqual([]);
  expect(await read(loads(PLACES.toSpliced(3, 0, "new")), loads(PLACES))).toEqual([]);
});

it("says nothing of a heading over a range, nor of what a formula left out before, where the years of a table moved on by one", async () => {
  expect(await read(loads([], [2019, 2020, 2021, 2022]), loads([], [2018, 2019, 2020]))).toEqual([]);
});
