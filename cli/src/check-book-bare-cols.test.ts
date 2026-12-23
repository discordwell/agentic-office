// ao check on a column put beside a list without the look of the list's others.
import { afterEach, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const HEAD = { font: { bold: true, color: "FFFFFF" }, fill: "1F4E79", border: "thin" } as const;
const LINED = { border: "thin" } as const;
const EUROS = { ...LINED, numFmt: "#,##0.00" } as const;
const FIELDS = ["Upper", "Lower", "Mill", "Chapel", "Weir"];

/** Sheet "Hay": a field a row from row 2 with its bales, their price and what they came to, a total, and in column E what `more` gives a row, from the heading on. */
function book(more: (row: number) => XCell | null = () => null, hidden = false): string {
  const s = new XSheet("Hay");
  s.cols.push({ min: 1, max: 4, width: 16 }, { min: 5, max: 5, width: 16, hidden });
  const line = (row: number, cells: (XCell | null)[]): void => {
    const last = more(row);
    s.line(row, 1, last === null ? cells : [...cells, last]);
  };
  line(1, ["Field", "Bales", "Price", "Came to"].map((v) => ({ v, s: HEAD })));
  FIELDS.forEach((v, k) => line(k + 2, [{ v, s: LINED }, { v: 40 + k, s: LINED }, { v: 3.5, s: EUROS }, { f: `B${k + 2}*C${k + 2}`, v: (40 + k) * 3.5, s: EUROS }]));
  line(7, [{ v: "Total", s: LINED }, { f: "SUM(B2:B6)", v: 210, s: LINED }, { v: "", s: LINED }, { f: "SUM(D2:D6)", v: 735, s: EUROS }]);
  return bookFile("Hay.xlsx", [s]);
}
async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
const fee = (row: number, look: XCell["s"], head: XCell["s"] = look): XCell | null =>
  row === 1 ? { v: "Carting", ...(head === undefined ? {} : { s: head }) } : row > 6 ? null : { v: 12.5 + row, ...(look === undefined ? {} : { s: look }) };

it("names once a new column whose heading and cells have not the look of the others, and the column to take it from", async () => {
  expect(await said(book((r) => fee(r, undefined)), book())).toEqual([
    '- sheet "Hay", column E: new beside the list and not in the look of its other columns: its heading has no fill and is not bold; its cells have no lines round them. Give E1 to E7 the font, fill, lines and alignment of D1 to D7, row by row (openpyxl: copy(old.font) and so on), and a number format that fits what stands there.',
  ]);
  expect(await said(book((r) => fee(r, EUROS, HEAD)), book())).toEqual([]);
});

it("says nothing of a column of formulas without the fill that only the cells typed in have", async () => {
  const YELLOW = { ...LINED, fill: "FFF2CC" } as const;
  const typed = (more: boolean): string => {
    const s = new XSheet("Hay");
    s.cols.push({ min: 1, max: 5, width: 16 });
    s.line(1, 1, ["Field", "Dry", "Wet", ...(more ? ["Late"] : [])].map((v) => ({ v, s: HEAD })));
    FIELDS.forEach((v, k) => s.line(k + 2, 1, [{ v, s: LINED }, { v: 40 + k, s: YELLOW }, { v: 30 + k, s: YELLOW }, ...(more ? [{ f: `B${k + 2}`, v: 40 + k, s: LINED }] : [])]));
    return bookFile("Hay.xlsx", [s]);
  };
  expect(await said(typed(true), typed(false))).toEqual([]);
});

it("says nothing of a note that stands beside the list, nor of a column out of sight", async () => {
  expect(await said(book((r) => fee(r, undefined), true), book())).toEqual([]);
  expect(await said(book((r) => (r === 1 ? { v: "Notes" } : r === 3 ? { v: "Wet" } : null)), book())).toEqual([]);
});

it("names it too beside a list that had only its first column to be filled in, over another that uses the same column", async () => {
  const orders = (isDone: boolean): string => {
    const s = new XSheet("Orders");
    const heads = ["Mill", "Loads", "Came to", "Least"].map((v) => ({ v, s: HEAD }));
    s.line(1, 1, isDone ? [...heads, { v: "Day" }] : heads);
    ["Weir", "Chapel", "Upper"].forEach((v, k) => s.line(k + 2, 1, isDone ? [{ v }, { v: 4 + k }, { v: 210 }, { v: 150 }, { v: "Tuesday" }] : [{ v }]));
    s.line(8, 1, ["Mill", "Field", "Load", "Bales", "Weight"].map((v) => ({ v, s: HEAD })));
    if (isDone) s.line(9, 1, [{ v: "Weir" }, { v: "Lower" }, { v: 1 }, { v: 40 }, { v: 600 }]);
    return bookFile("Hay.xlsx", [s]);
  };
  expect(await said(orders(true), orders(false))).toEqual([expect.stringContaining('sheet "Orders", column E: new beside the list and not in the look of its other columns: its heading has no fill and is not bold.')]);
});
