// Rows for one of two lists that stand side by side: only the list a row goes into gets its formulas, looks and rules.
import { expect, test } from "vitest";
import { change, read, type BookChanged, type BookEdit } from "../index.ts";
import { book, DAY, MONEY, partsOf, type Given } from "../testing/book.ts";

const boats = (n: number, row: number): Given[] => (row > n + 1 ? [null, null, null] : [`Gig ${row - 1}`, 10 * row, { f: `B${row}*2`, v: 20 * row }]);
const berths = (n: number, row: number): Given[] => (row > n + 1 ? [] : [{ v: `Pier ${row - 1}`, s: MONEY }, { v: row, s: MONEY }, { f: `F${row}*3`, v: 3 * row, s: MONEY }]);
const RULE = '<conditionalFormatting sqref="E2:G4"><cfRule type="expression" priority="1"><formula>$F2&gt;3</formula></cfRule></conditionalFormatting>';
/** So many boats in A to C and berths in E to G, a sum over each list's last column in I1 and J1, and a rule over the berths. */
const harbour = (left: number, right: number): Uint8Array =>
  book([{
    name: "Quay",
    rows: [["Boat", "Fee", "Twice", null, "Berth", "Rate", "Cost", null, { f: `SUM(C2:C${left + 1})` }, { f: `SUM(G2:G${right + 1})` }], ...Array.from({ length: Math.max(left, right) }, (_, k) => [...boats(left, k + 2), null, ...berths(right, k + 2)])],
    after: RULE,
  }]);
async function changed(file: Uint8Array, edits: readonly BookEdit[]): Promise<BookChanged> {
  const r = await change(file, edits, { author: "Ann Teal" });
  if (!r.ok || r.format !== "workbook") throw new Error(JSON.stringify(r));
  return r;
}
const sheetOf = (file: Uint8Array): string => partsOf(file).get("/xl/worksheets/sheet1.xml") ?? "";
/** The cells that a row of the sheet has in the file, also those with a look alone. */
const cellsIn = (file: Uint8Array, row: number): string[] => [...(new RegExp(`<row r="${row}"(?:[^>]*[^/])?>.*?</row>`, "su").exec(sheetOf(file))?.[0] ?? "").matchAll(/<c r="(\w+)"/gu)].map((m) => m[1] ?? "");

test("a line of a new row that holds cells of one list alone fills that list's formulas, between rows of both too", async () => {
  const file = harbour(5, 3);
  const rows = async (text: string, after: number): Promise<string[]> => cellsIn((await changed(file, [{ after: `Quay!${after}:${after}`, text }])).file, after + 1);
  expect(await rows("+ | Gig 9 | 50", 4)).toEqual(["A5", "B5", "C5"]);
  expect(await rows("+ |  |  |  |  | Pier 9 | 5", 4)).toEqual(["E5", "F5", "G5"]);
  // Between two berths the row has their look, and no formula of theirs.
  const between = await changed(file, [{ after: "Quay!3:3", text: "+ | Gig 9 | 50" }]);
  expect(between.changes.find((c) => c.kind === "added")?.holds.map((c) => c.cell)).toEqual(["A4", "B4", "C4"]);
});

const row = (r: BookChanged, line: string): string | null | undefined => r.changes.find((c) => c.line === `Quay!${line}` && c.kind === "added")?.now;
/** Two lists with their totals: so many boats, and so many payments by their days. */
const paid = (left: number, right: number): Uint8Array => {
  const total = (n: number, [a, b]: readonly [string, string]): Given[] => ["Total", null, { f: `SUM(${a}2:${a}${n + 1})`, v: 0 }].slice(0, b === "" ? 0 : 3) as Given[];
  const at = (n: number, r: number, own: Given[], sum: Given[]): Given[] => (r <= n + 1 ? own : r === n + 2 ? sum : [null, null, null]);
  const most = Math.max(left, right) + 2;
  return book([{ name: "Quay", rows: [["Boat", "Fee", "Twice", null, "Day", "Paid", "Net"], ...Array.from({ length: most - 1 }, (_, k) => {
    const r = k + 2;
    return [...at(left, r, boats(left, r), total(left, ["C", "C"])), null, ...at(right, r, [{ v: 46480 + r, s: DAY }, r, { f: `F${r}*3`, v: 3 * r }], total(right, ["G", "G"]))];
  })] }]);
};

test("rows go in over a list's own total where the list beside it goes on, and that total alone moves down", async () => {
  for (const [left, right] of [[6, 3], [4, 4]] as const) {
    const r = await changed(paid(left, right), [{ into: "Quay!E1", rows: [{ Day: { date: "2027-05-01" }, Paid: 9 }, { Day: { date: "2027-05-02" }, Paid: 8 }] }]);
    const cells = await read(r.file, { part: "Quay" });
    if (!cells.ok || cells.format !== "workbook") throw new Error("unread");
    const formula = (cell: string): string | null | undefined => cells.cells.find((c) => c.cell === cell)?.formula;
    expect([formula(`G${right + 2}`), formula(`G${right + 3}`), formula(`G${right + 4}`), formula(`C${left + 2}`)]).toEqual([`=F${right + 2}*3`, `=F${right + 3}*3`, `=SUM(G2:G${right + 3})`, `=SUM(C2:C${left + 1})`]);
  }
});

test("of two rows put in at one place each takes the formulas of its own list", async () => {
  const r = await changed(harbour(5, 5), [{ after: "Quay!3:3", text: "+ | Gig 9 | 50" }, { after: "Quay!3:3", text: "+ |  |  |  |  | Pier 9 | 5" }]);
  expect(r.notes).toEqual([]);
  expect([row(r, "4:4"), row(r, "5:5")]).toEqual(["4 | Gig 9 | 50 | → 100", "5 |  |  |  |  | Pier 9 | 5.00 | → 15.00"]);
});

const BOATS: readonly (readonly Given[])[] = [["Boat", "Fee"], ["Gig", 300], ["Punt", 100], ["Raft", 200], ["Skiff", 50]];
/** Four boats and their fees, and from the column `gap` further on what stands beside them. */
const moored = (gap: number, ...more: readonly (readonly Given[])[]): Uint8Array =>
  book([{ name: "Quay", rows: Array.from({ length: Math.max(5, ...more.map((column) => column.length)) }, (_, k): Given[] => [...(BOATS[k] ?? [null, null]), ...more.flatMap((column) => [...Array<null>(gap).fill(null), column[k] ?? null])]) }]);
const lists = async (file: Uint8Array): Promise<unknown> => {
  const r = await read(file);
  return r.ok && r.format === "workbook" ? r.lists.map((l) => l.cells) : r;
};
const columnOf = async (file: Uint8Array, col: string): Promise<unknown[]> => {
  const r = await read(file);
  return r.ok && r.format === "workbook" ? r.cells.filter((c) => new RegExp(`^${col}\\d+$`, "u").test(c.cell)).map((c) => c.value) : [];
};

test("one column past an empty one is a list of its own, of words or of figures: a sort, a filter and new rows leave it alone", async () => {
  for (const [gap, col, beside] of [[1, "D", ["Item", "Rope", "Oar", "Bell", "Lamp"]], [1, "D", ["Item", 4, 3, 2, 1]], [2, "E", ["Item", "Rope", "Oar", "Bell", "Lamp"]], [2, "E", ["Item", 4, 3, 2, 1]], [1, "D", ["Item", 4, 3]]] as const) {
    const file = moored(gap, beside);
    const end = beside.length;
    expect(await lists(file)).toEqual(["A1:B5", `${col}1:${col}${end}`]);
    const sorted = await changed(file, [{ sort: "Quay!A1", by: "Fee" }]);
    expect([await columnOf(sorted.file, "A"), await columnOf(sorted.file, col)]).toEqual([["Boat", "Skiff", "Punt", "Raft", "Gig"], [...beside]]);
    expect(sheetOf((await changed(file, [{ filter: "Quay!A1" }])).file)).toContain('<autoFilter ref="A1:B5"');
    const longer = await changed(file, [{ rows: [["Dory", 70]], into: "Quay!A1" }]);
    expect(longer.changes.map((c) => [c.kind, c.now])).toEqual([["added", "6 | Dory | 70"]]);
    // Between two rows, the list that has a column for each value takes them.
    const among = await changed(file, [{ rows: [["Dory", 70]], after: "Quay!3:3" }]);
    expect(among.changes.map((c) => [c.kind, c.now])).toEqual([["added", "4 | Dory | 70"]]);
  }
});

