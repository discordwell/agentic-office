// ao check on totals along a row that leave out a column of it: a new month put in right before them, as a script that
// inserts a column leaves them, and a column that one counted before the change. A chart that draws the months is named so too.
import { afterEach, describe, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

async function said(now: string, ...old: string[]): Promise<string[]> {
  const { text } = await runAo(["check", now, ...old.flatMap((o) => ["--against", o])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ") && /leaves? out|draws columns/u.test(l));
}

const FIELDS = ["North", "South", "Brook", "Hill"];
const MONTHS = ["Jan", "Feb", "Mar", "Apr"];
const FIVE = [...MONTHS, "May"];
const letter = (col: number): string => String.fromCharCode(64 + col);
interface Made {
  readonly heads?: readonly string[];
  /** The heading of the total's column, and what its cell in a row adds up. */
  readonly total?: string;
  readonly sum?: (row: number) => string;
  /** The columns the chart draws, as "B:E". */
  readonly drawn?: string;
  readonly title?: string;
}

/** Sheet "Bales": a field a row with its bales a month, then their total; a line of each field in a chart. */
function book({ heads = MONTHS, total = "Total", sum = (r) => `SUM(B${r}:${letter(heads.length + 1)}${r})`, drawn = `B:${letter(heads.length + 1)}`, title = "Bales by month" }: Made = {}): string {
  const s = new XSheet("Bales");
  s.cols.push({ min: 1, max: 9, width: 12 });
  s.line(1, 1, [{ v: "Field" }, ...heads.map((v) => ({ v })), { v: total }]);
  FIELDS.forEach((v, k) => {
    const cells: XCell[] = [{ v }, ...heads.map((_, m) => ({ v: 40 + 7 * k + m }))];
    s.line(k + 2, 1, [...cells, { f: sum(k + 2), v: 170 + 28 * k }]);
  });
  const [from = "", to = ""] = drawn.split(":");
  const at = (row: number): string => `Bales!$${from}$${row}:$${to}$${row}`;
  const cat = heads.slice(from.charCodeAt(0) - 66, to.charCodeAt(0) - 65);
  s.chart = {
    title,
    from: [0, 8],
    to: [8, 22],
    series: FIELDS.map((_, k) => ({ name: `Bales!$A$${k + 2}`, cat: at(1), val: at(k + 2) })),
    cache: FIELDS.map((_, k) => ({ cat, val: cat.map((__, m) => 40 + 7 * k + m) })),
  };
  return bookFile("Bales.xlsx", [s]);
}

describe("ao check on totals along a row", () => {
  it("names those that leave out a month put in right before them, with the range over all of it, and the chart that ends there", async () => {
    expect(await said(book({ heads: FIVE, sum: (r) => `SUM(B${r}:E${r})`, drawn: "B:E" }), book())).toEqual([
      '- sheet "Bales", G2 to G5: total columns B to E and leave out column F, "May", new beside them. Make G2 `=SUM(B2:F2)`, and the others so, or say in your reply why column F is not counted.',
      '- sheet "Bales", chart 1 "Bales by month": draws columns B to E and leaves out column F, "May", new beside them. Have each of its series and their categories read on to column F, or say in your reply why it ends before.',
    ]);
    expect(await said(book({ heads: FIVE }), book())).toEqual([]);
  });

  it("names two new months as one", async () => {
    expect(await said(book({ heads: [...FIVE, "Jun"], sum: (r) => `SUM(B${r}:E${r})` }), book())).toEqual([
      '- sheet "Bales", H2 to H5: total columns B to E and leave out columns F to G, "May" to "Jun", new beside them. Make H2 `=SUM(B2:G2)`, and the others so, or say in your reply why columns F to G are not counted.',
    ]);
  });

  it("names the one that counted a column before the change", async () => {
    expect(await said(book({ sum: (r) => (r === 3 ? "SUM(B3:D3)" : `SUM(B${r}:E${r})`) }), book())).toEqual([
      '- sheet "Bales", F3: totals columns B to D and leaves out column E, "Apr", which it counted before. Make it `=SUM(B3:E3)`, or say in your reply why column E is not counted.',
    ]);
  });

  it("says nothing of one that was given another heading with its range", async () => {
    expect(await said(book({ total: "Since February", sum: (r) => `SUM(C${r}:E${r})` }), book())).toEqual([]);
    expect(await said(book({ sum: (r) => `SUM(C${r}:E${r})` }), book())).toEqual([expect.stringContaining('F2 to F5: total columns C to E and leave out column B, "Jan", which they counted before')]);
  });

  it("says nothing of a total of a part of the year, of a chart of a set time, or of what the old file left out", async () => {
    const short = { sum: (r: number) => `SUM(B${r}:E${r})`, drawn: "B:E" };
    for (const total of ["Q1", "Total to Apr", "Last 4 months"]) {
      const same = { total, title: "Bales, January to April" };
      expect(await said(book({ ...short, ...same, heads: FIVE }), book(same))).toEqual([]);
    }
    const three = { sum: (r: number) => `SUM(B${r}:D${r})`, drawn: "B:D" };
    expect(await said(book({ ...three, heads: FIVE }), book(three))).toEqual([]);
    expect(await said(book({ ...short, heads: [...MONTHS, "Remarks"] }), book())).toEqual([]);
  });

  it("says nothing where the total counts the new month in another way", async () => {
    expect(await said(book({ heads: FIVE, sum: (r) => `SUM(B${r}:E${r})+F${r}` }), book())).toEqual([]);
  });
});
