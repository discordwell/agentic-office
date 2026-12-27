// ao check on a workbook whose total leaves out a row of its list: the last one of a new file that a script wrote, one that
// the total counted before the change, or one that the other totals of its row count. Rows the change put in are said by
// another line, once.
import { afterEach, describe, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

async function totals(now: string, ...old: string[]): Promise<string[]> {
  const { text } = await runAo(["check", now, ...old.flatMap((o) => ["--against", o])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ") && /total/u.test(l));
}

/** Sheet "Baling": so many fields with their trips and tonnes, and the cells of a total row under them. */
function book(fields: number, total: readonly XCell[], label: (k: number) => string = (k) => `Field ${k + 1}`): string {
  const s = new XSheet("Baling");
  s.cols.push({ min: 1, max: 3, width: 14 });
  s.line(1, 1, [{ v: "Field" }, { v: "Trips" }, { v: "Tonnes" }]);
  for (let k = 0; k < fields; k++) s.line(k + 2, 1, [{ v: label(k) }, { v: k + 3 }, { v: 10 * k + 45 }]);
  s.line(fields + 2, 1, [{ v: "All" }, ...total]);
  return bookFile("Baling.xlsx", [s]);
}
const sums = (first: number, last: number): XCell[] => ["B", "C"].map((c) => ({ f: `SUM(${c}${first}:${c}${last})`, v: 1 }));

describe("ao check on totals that leave out a row of their list", () => {
  it("names those of a new file that end a row too soon, with the range over the whole list", async () => {
    expect(await totals(book(5, sums(2, 5)))).toEqual([
      '- sheet "Baling", B7 to C7: total rows 2 to 5 and leave out row 6, right above them. Make B7 `=SUM(B2:B6)`, and the others so, or say in your reply why row 6 is not counted.',
    ]);
    expect(await totals(book(5, sums(2, 6)))).toEqual([]);
  });

  it("names one that counted a row before the change, and nothing the old file had", async () => {
    const [line, ...rest] = await totals(book(5, [sums(3, 6)[0] ?? {}]), book(5, [sums(2, 6)[0] ?? {}]));
    expect(rest).toEqual([]);
    expect(line).toBe('- sheet "Baling", B7: totals B3:B6 and leaves out row 2, which it counted before. Make it `=SUM(B2:B6)`, or say in your reply why row 2 is not counted.');
    expect(await totals(book(5, sums(3, 6)))).toEqual([]);
    expect(await totals(book(5, sums(2, 5), (k) => `Plot ${k + 1}`), book(5, sums(2, 5)))).toEqual([]);
  });

  it("says nothing of one that was given another label with its range", async () => {
    const hives = (label: string, first: number, last = 7): string => {
      const s = new XSheet("Hives");
      s.line(1, 1, [{ v: "Hive" }, { v: "Honey (kg)" }]);
      ["Tern", "Alder", "Heron", "Kelpie", "Osprey", "Teal"].forEach((v, k) => s.line(k + 2, 1, [{ v }, { v: 31 - 3 * k }]));
      s.line(9, 1, [{ v: label }, { f: `AVERAGE(B${first}:B${last})`, v: 20 }]);
      return bookFile("Hives.xlsx", [s]);
    };
    expect(await totals(hives("Average of the three best", 2, 4), hives("Average", 2))).toEqual([]);
    expect(await totals(hives("Average", 5), hives("Average", 2))).toEqual([expect.stringContaining("B9: totals B5:B7 and leaves out rows 2 to 4, which it counted before")]);
  });

  it("names one on another sheet than its list, whose rows moved down", async () => {
    const made = (first: number, total: string): string => {
      const [list, sum] = [new XSheet("Baling"), new XSheet("Sums")];
      if (first > 2) list.line(1, 1, [{ v: "Baling of the summer" }]);
      list.line(first - 1, 1, [{ v: "Field" }, { v: "Trips" }]);
      for (let k = 0; k < 5; k++) list.line(first + k, 1, [{ v: `Field ${k + 1}` }, { v: k + 3 }]);
      sum.line(1, 1, [{ v: "Trips in all" }, { f: total, v: 1 }]);
      return bookFile("Baling.xlsx", [list, sum]);
    };
    const old = made(2, "SUM(Baling!B2:B6)");
    expect(await totals(made(4, "SUM(Baling!B4:B7)"), old)).toEqual([
      '- sheet "Sums", B1: totals Baling!B4:B7 and leaves out row 8, which it counted before. Make it `=SUM(Baling!B4:B8)`, or say in your reply why row 8 is not counted.',
    ]);
    expect(await totals(made(4, "SUM(Baling!B4:B8)"), old)).toEqual([]);
  });

  it("says nothing of one that begins at a line which already holds what the rows above it come to", async () => {
    const ending = (carried: number, ...slips: readonly (readonly [string, number])[]): string => {
      const s = new XSheet("Baling");
      const lines = [["Written down", 412], ...slips, ["Added up again", carried], ["Counted twice", -35]] as const;
      const last = lines.length + 1;
      s.line(1, 1, [{ v: "From the slip to the barn" }, { v: "Tonnes" }]);
      for (const [k, [name, tonnes]] of lines.entries()) s.line(k + 2, 1, [{ v: name }, { v: tonnes }]);
      s.line(last + 1, 1, [{ v: "In the barn" }, { f: `SUM(B${last - 1}:B${last})`, v: carried - 35 }]);
      return bookFile("Baling.xlsx", [s]);
    };
    const old = book(5, sums(2, 6));
    expect(await totals(ending(430, ["Slip in adding", 18]), old)).toEqual([]);
    expect(await totals(ending(412), old)).toEqual([]);
    expect(await totals(ending(425), old)).toEqual([expect.stringContaining("leaves out row 2, where the list begins")]);
    // More lines than one before the first it takes are how it was come to, or what it was reckoned with.
    expect(await totals(ending(425, ["Slip in adding", 18]), old)).toEqual([]);
  });

  it("names one that takes fewer rows than the other totals of its row, of a file with no old one", async () => {
    const s = new XSheet("Baling");
    s.line(1, 1, [{ v: "Field" }, { v: "June" }, { v: "July" }, { v: "August" }]);
    for (const r of [2, 3, 4, 7, 8, 9]) s.line(r, 1, [{ v: `Field ${r}` }, { v: r * 3 }, { v: r * 4 }, { v: r * 5 }]);
    const under = (row: number, first: number, ...last: readonly number[]): void =>
      s.line(row, 1, [{ v: "All" }, ...last.map((to, k) => ({ f: `SUM(${"BCD"[k] ?? ""}${first}:${"BCD"[k] ?? ""}${to})`, v: 1 }))]);
    under(5, 2, 4, 4, 4);
    under(10, 7, 9, 8, 9);
    const lines = await totals(bookFile("Baling.xlsx", [s]));
    expect(lines).toEqual([
      '- sheet "Baling", C10: totals C7:C8 and leaves out row 9, which the other totals of its row count. Make it `=SUM(C7:C9)`, or say in your reply why row 9 is not counted.',
    ]);
  });

  it("takes a heading that a change set over the list for no row it leaves out", async () => {
    const old = new XSheet("Baling");
    const now = new XSheet("Baling");
    for (const [s, more] of [[old, []], [now, [4]]] as const) {
      s.line(1, 1, [{ v: "Field" }, { v: "Trips" }, ...more.map((v) => ({ v }))]);
      for (let k = 0; k < 6; k++) s.line(k + 2, 1, [{ v: `Field ${k + 1}` }, { v: k + 3 }, ...more.map((v) => ({ v: v + k }))]);
      s.line(8, 1, [{ v: "All" }, { f: "SUM(B2:B7)", v: 33 }]);
    }
    expect(await totals(bookFile("Baling.xlsx", [now]), bookFile("Baling as it was.xlsx", [old]))).toEqual([]);
  });

  it("takes what was in hand, over a list that the closing line takes from it, for no row left out", async () => {
    const list = new XSheet("Baling");
    list.line(1, 1, [{ v: "Field" }, { v: "Trips" }]);
    for (let k = 0; k < 5; k++) list.line(k + 2, 1, [{ v: `Field ${k + 1}` }, { v: k + 3 }]);
    const store = (closing: string): XSheet => {
      const s = new XSheet("Store");
      s.line(1, 1, [{ v: "Line" }, { v: "Bales" }]);
      s.line(2, 1, [{ v: "In the barn in June" }, { v: 400 }]);
      for (let k = 0; k < 5; k++) s.line(k + 3, 1, [{ v: `Sold in week ${k + 1}` }, { v: k + 21 }]);
      s.line(8, 1, [{ v: "Sold, all" }, { f: "SUM(B3:B7)", v: 115 }]);
      s.line(9, 1, [{ v: "Left" }, { f: closing, v: 285 }]);
      return s;
    };
    const old = bookFile("Baling as it was.xlsx", [list]);
    expect(await totals(bookFile("Baling.xlsx", [list, store("B2-B8")]), old)).toEqual([]);
    expect(await totals(bookFile("Baling.xlsx", [list, store("400-B8")]), old)).toHaveLength(1);
  });

  it("takes what a cash book opens with for no row that its change leaves out, and for one that its balance does", async () => {
    const cash = (label?: string): string => {
      const s = new XSheet("Cash");
      s.line(1, 1, [{ v: "No." }, { v: "What" }, { v: "Sum" }]);
      const lines = [["In hand on 1 January", 320], ["Quay dues", -45], ["Hire of the punts", 180], ["Rope", -28], ["Hire of the gigs", 95], ["Paint", -61]] as const;
      for (const [k, [what, sum]] of lines.entries()) s.line(k + 2, 1, [{ v: k + 1 }, { v: what }, { v: sum }]);
      if (label !== undefined) s.line(9, 1, [{ v: label }, null, { f: "SUM(C3:C7)", v: 141 }]);
      return bookFile("Cash.xlsx", [s]);
    };
    expect(await totals(cash("Change since 1 January"), cash())).toEqual([]);
    expect(await totals(cash("In hand on 31 March"), cash())).toEqual([expect.stringContaining("C9: totals C3:C7 and leaves out row 2, where the list begins")]);
  });

  it("takes the lines that the counted ones are worked out from for no rows left out, and a line that one is a part of for one", async () => {
    const list = new XSheet("Baling");
    list.line(1, 1, [{ v: "Field" }, { v: "Trips" }]);
    for (let k = 0; k < 5; k++) list.line(k + 2, 1, [{ v: `Field ${k + 1}` }, { v: k + 3 }]);
    const old = bookFile("Baling as it was.xlsx", [list]);
    const sheet = (...lines: readonly (readonly [string, XCell])[]): string => {
      const s = new XSheet("Store");
      s.line(1, 1, [{ v: "Line" }, { v: "Bales" }]);
      for (const [k, [name, cell]] of lines.entries()) s.line(k + 2, 1, [{ v: name }, cell]);
      return bookFile("Baling.xlsx", [list, s]);
    };
    const moved = sheet(
      ...([["Dry bales in June", { v: 400 }], ["Dry bales in July", { v: 380 }], ["Weight when wet", { v: 450 }], ["Brought in before", { v: -38 }]] as const),
      ...([["Lost in drying", { f: "B3-B2", v: -20 }], ["Gained in the rain", { f: "B4-B3", v: 70 }], ["Carried on", { f: "SUM(B5:B7)", v: 12 }]] as const),
    );
    expect(await totals(moved, old)).toEqual([]);
    const barn = (next: string, cell: XCell): string =>
      sheet(["Barn", { v: 500 }], [next, cell], ["Twine", { v: 200 }], ["Fuel", { v: 90 }], ["All", { f: "SUM(B3:B5)", v: 340 }]);
    expect(await totals(barn("Rise since June", { f: "B2-450", v: 50 }), old)).toEqual([]);
    expect(await totals(barn("Fee on the barn", { f: "B2*0.1", v: 50 }), old)).toEqual([expect.stringContaining("leaves out row 2, where the list begins")]);
  });

  it("leaves a row the change put in to the line that names such rows", async () => {
    const lines = await totals(book(5, sums(2, 5)), book(4, sums(2, 5)));
    expect(lines).toHaveLength(1);
    expect(lines[0]).toContain("row 6: no total counts it");
  });

  /** Sheet "Barns": five barns with bales, their weight and whether it is let, a row of totals and rows of parts of them under it. */
  const barns = (last: number, fifth: XCell = { f: "C6*0.25", v: 11 }): string => {
    const s = new XSheet("Barns");
    s.line(1, 1, [{ v: "Barn" }, { v: "Keeper" }, { v: "Bales" }, { v: "Tonnes" }, { v: "Let" }]);
    for (const [k, name] of ["North", "South", "Upper", "Lower", "Yard"].entries())
      s.line(k + 2, 1, [{ v: name }, { v: `Keeper ${k + 1}` }, { v: 40 + k }, k === 4 ? fifth : { f: `C${k + 2}*0.25`, v: 10 + k / 4 }, { v: k === 1 ? "No" : "Yes" }]);
    s.line(7, 1, [{ v: "Totals" }, {}, { f: `SUM(C2:C${last})`, v: 1 }, { f: `SUM(D2:D${last})`, v: 1 }]);
    s.line(8, 1, [{ v: "Total let" }, {}, {}, { f: `SUMIF(E2:E${last},"Yes",D2:D${last})`, v: 1 }]);
    s.line(9, 1, [{ v: "Not let" }, {}, {}, { f: `SUMIF(E2:E${last},"No",D2:D${last})`, v: 1 }]);
    s.line(10, 1, [{ v: "Total weighed" }, {}, {}, { v: 55 }]);
    s.line(11, 1, [{ v: "Difference" }, {}, {}, { f: "D10-D7", v: 1 }]);
    return bookFile("Barns.xlsx", [s]);
  };

  it("names a row of totals with other totals under it, and the formulas that end where it does", async () => {
    expect(await totals(barns(5))).toEqual([
      '- sheet "Barns", C7 to D7: total rows 2 to 5 and leave out row 6, right above them; D8 to D9 end there too. Make C7 `=SUM(C2:C6)`, and the others so, or say in your reply why row 6 is not counted.',
    ]);
    expect(await totals(barns(6))).toEqual([]);
  });

  it("says nothing of one over a row that is worked out in another way than the list", async () => {
    expect(await totals(barns(5, { f: "SUM(D2:D5)*0.1", v: 4 }))).toEqual([]);
  });
});
