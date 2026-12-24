// ao check on the next month put after the last of a sheet without the number format of the months before it.
import { afterEach, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const MONTH = { numFmt: "mmm-yy" } as const;
const TONS = { numFmt: "#,##0;(#,##0)" } as const;
/** The last days of July to October 2031. */
const ENDS = [48060, 48091, 48121, 48152];
const DAYS = ENDS.map((v): XCell => ({ v, s: MONTH }));
const ROWS = ["Barley", "Oats", "Rye"];

/** Sheet "Stocks": a store a row, a month a column from B on under `heads`, and in the next column what `more` gives rows 1 to 5. */
function book(heads: readonly XCell[], more: readonly (XCell | null)[] = []): string {
  const s = new XSheet("Stocks");
  s.cols.push({ min: 1, max: 8, width: 14 });
  const line = (row: number, cells: readonly XCell[]): void => {
    const last = more[row - 1] ?? null;
    s.line(row, 1, last === null ? [...cells] : [...cells, last]);
  };
  line(1, [{ v: "Store" }, ...heads]);
  ROWS.forEach((v, k) => line(k + 2, [{ v }, ...heads.map((_, m) => ({ v: 41_000 + 100 * k + m, s: TONS }))]));
  line(5, [{ v: "In all" }, ...heads.map((_, m) => ({ f: `SUM(${"BCDE"[m] ?? ""}2:${"BCDE"[m] ?? ""}4)`, v: 123_300 + 3 * m, s: TONS }))]);
  return bookFile("Stocks.xlsx", [s]);
}
async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => /goes on from|in the look/u.test(l));
}
const NOVEMBER = 48182;
const next = (head: XCell, look?: XCell["s"]): XCell[] => {
  const s = look === undefined ? {} : { s: look };
  return [head, { v: 41_004, ...s }, { v: 41_104, ...s }, { v: 41_204, ...s }, { f: "SUM(F2:F4)", v: 123_312, ...s }];
};

it("names the next month whose day and figures have not the number format of those before it", async () => {
  expect(await said(book(DAYS, next({ v: NOVEMBER, s: { numFmt: "yyyy-mm-dd" } })), book(DAYS))).toEqual([
    '- sheet "Stocks", column F: goes on from column E without its number format in 5 cells: F1 shows "2031-11-30" and would show "Nov-31" as E1 does, F2 shows "41004" and would show "41,004" as E2 does. Give each cell of F the look of the one beside it in E (openpyxl: new._style = copy(old._style)).',
  ]);
  expect(await said(book(DAYS, next({ v: NOVEMBER, s: MONTH }, TONS)), book(DAYS))).toEqual([]);
});

it("names it once under months in words, and the format alone where the file holds no value of a formula", async () => {
  const words = (...all: string[]): XCell[] => all.map((v) => ({ v }));
  const old = book(words("Jul 2031", "Aug 2031", "Sep 2031", "Oct 2031"));
  expect(await said(book(words("Jul 2031", "Aug 2031", "Sep 2031", "Oct 2031"), next({ v: "Nov 2031" })), old)).toEqual([expect.stringContaining('column F: goes on from column E without its number format in 4 cells: F2 shows "41004"')]);
  expect(await said(book(words("Jul 2031", "Aug 2031", "Sep 2031", "Oct 2031"), [{ v: "Nov 2031" }, null, null, null, { f: "SUM(E2:E4)" }]), old)).toEqual([
    expect.stringContaining("without its number format in one cell: F5 has none, and E5 has `#,##0;(#,##0)`."),
  ]);
});

it("says nothing of a column that is no next month, nor of one that stood there before", async () => {
  expect(await said(book(DAYS, next({ v: "Loads" })), book(DAYS))).toEqual([]);
  expect(await said(book(DAYS, next({ v: "Change", s: MONTH })), book(DAYS))).toEqual([]);
  const plain = book(DAYS, next({ v: NOVEMBER, s: MONTH }));
  expect(await said(plain, plain)).toEqual([]);
  // A day a year on is another heading than the next month's.
  expect(await said(book(DAYS, next({ v: NOVEMBER + 365, s: MONTH })), book(DAYS))).toEqual([]);
});
