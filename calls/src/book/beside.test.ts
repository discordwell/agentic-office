// Rows for one of two lists that stand side by side: only the list a row goes into gets its formulas, looks and rules.
import { expect, test } from "vitest";
import { change, compare, type BookChanged, type BookEdit } from "../index.ts";
import { book, MONEY, partsOf, type Given } from "../testing/book.ts";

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

test("a row below the end of the shorter of two lists takes nothing of that list, and the answer says which list it is in", async () => {
  // Five rows of boats, three of berths: under the last boat, and between two boats past the berths.
  for (const [file, after] of [[harbour(4, 3), 5], [harbour(5, 3), 5]] as const) {
    const r = await changed(file, [{ rows: [["Gig 9", 50]], after: `Quay!${after}:${after}` }]);
    expect(cellsIn(r.file, after + 1)).toEqual([`A${after + 1}`, `B${after + 1}`, `C${after + 1}`]);
    expect(sheetOf(r.file)).toContain('sqref="E2:G4"');
    expect(sheetOf(r.file)).toContain("<f>SUM(G2:G4)</f>");
    const own = r.changes.find((c) => c.kind === "added");
    expect(own).toMatchObject({ now: `${after + 1} | Gig 9 | 50 | → 100`, list: `Quay!A1:C${after === 5 && file.length === harbour(4, 3).length ? 6 : 7}` });
    const again = await compare(file, r.file);
    expect(again.ok && again.changes.map((c) => c.id)).toEqual(r.changes.map((c) => c.id));
  }
});

test("a line of a new row that holds cells of one list alone fills that list's formulas, between rows of both too", async () => {
  const file = harbour(5, 3);
  const rows = async (text: string, after: number): Promise<string[]> => cellsIn((await changed(file, [{ after: `Quay!${after}:${after}`, text }])).file, after + 1);
  expect(await rows("+ | Gig 9 | 50", 4)).toEqual(["A5", "B5", "C5"]);
  expect(await rows("+ |  |  |  |  | Pier 9 | 5", 4)).toEqual(["E5", "F5", "G5"]);
  // Between two berths the row has their look, and no formula of theirs.
  const between = await changed(file, [{ after: "Quay!3:3", text: "+ | Gig 9 | 50" }]);
  expect(between.changes.find((c) => c.kind === "added")?.holds.map((c) => c.cell)).toEqual(["A4", "B4", "C4"]);
});

test("a row put in with no cells is of the list it parts, and not of the one it stands under", async () => {
  const r = await changed(harbour(5, 3), [{ into: "Quay", text: "insert 1 row after 4" }]);
  expect(cellsIn(r.file, 5)).toEqual(["C5"]);
  const both = await changed(harbour(5, 3), [{ into: "Quay", text: "insert 1 row after 3" }]);
  expect(cellsIn(both.file, 4)).toEqual(["C4", "E4", "F4", "G4"]);
});

test("columns past an empty one whose formulas read the rows before it are of the same list", async () => {
  const rows = [["Boat", "Fee", null, "Pays", "Tax"], ...[2, 3, 4, 5].map((row): Given[] => [`Gig ${row}`, 10 * row, null, "monthly", { f: `B${row}*0.2`, v: 2 * row }])];
  const r = await changed(book([{ name: "Quay", rows }]), [{ into: "Quay", rows: [{ Boat: "Gig 9", Fee: 50, Pays: "yearly" }] }]);
  expect(r.changes.map((c) => c.now)).toEqual(["6 | Gig 9 | 50 |  | yearly | → 10"]);
});
