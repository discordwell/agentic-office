// What two people do to one workbook in a day, joined: rows under a list on both sides, formulas filled down, sheets
// copied and renamed, figures that another program rounds, and the same join made once more.
import { expect, test } from "vitest";
import { join, read, type BookJoined, type BookReading, type JoinOptions } from "../index.ts";
import { book, type Cell } from "../testing/books.ts";

async function joined(base: Uint8Array, theirs: Uint8Array, now: Uint8Array, more: Partial<JoinOptions> = {}): Promise<BookJoined> {
  const r = await join({ base, theirs, now }, { author: "Ann Teal", ...more });
  if (!r.ok || r.format !== "workbook") throw new Error(JSON.stringify(r));
  return r;
}
async function seen(file: Uint8Array): Promise<BookReading> {
  const r = await read(file);
  if (!r.ok || r.format !== "workbook") throw new Error(JSON.stringify(r));
  return r;
}
/** The values of a column of a sheet, from its second row on. */
async function column(file: Uint8Array, sheet: string, letter: string): Promise<unknown[]> {
  return (await seen(file)).cells.filter((c) => c.sheet === sheet && c.cell.startsWith(letter) && c.cell !== `${letter}1`).map((c) => c.value);
}

type Priced = readonly [name: string, price: number];
const PRICES: readonly Priced[] = [["Rope", 10], ["Tar", 20], ["Paint", 30]];
const priced = (rows: readonly Priced[]): Cell[][] => [["Article", "Price"], ...rows.map((r) => [...r])];
const total = (rows: readonly Priced[]): Cell[][] => [...priced(rows), ["All", { f: `SUM(B2:B${rows.length + 1})`, v: rows.reduce((n, r) => n + r[1], 0) }]];

test("a row whose name one side makes longer, and the other prices, is one row", async () => {
  const of = (row: Priced): Uint8Array => book({ Prices: total([PRICES[0] as Priced, row]) });
  const r = await joined(of(["Tar", 20]), of(["Tar, black", 22]), of(["Tar 5 l", 25]));
  expect(await column(r.file, "Prices", "B")).toEqual([10, 25, 35]);
  expect(r.clashes.map((c) => c.line)).toEqual(["Prices!A3", "Prices!B3"]);
});
