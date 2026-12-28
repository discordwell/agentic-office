// Rows for one of two lists that stand side by side: only the list a row goes into gets its formulas, looks and rules.
import { expect, test } from "vitest";
import { change, compare, read, type BookChanged, type BookEdit } from "../index.ts";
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
  const rows = [["Boat", "Fee", null, "Pays", "Balance"], ...[2, 3, 4, 5].map((row): Given[] => [`Gig ${row}`, 10 * row, null, "monthly", { f: row === 2 ? "B2" : `E${row - 1}+B${row}`, v: [20, 50, 90, 140][row - 2] ?? 0 }])];
  const r = await changed(book([{ name: "Quay", rows }]), [{ after: "Quay!5:5", text: "+ | Gig 9 | 50" }]);
  expect(r.changes.map((c) => c.now)).toEqual(["6 | Gig 9 | 50 |  |  | → 190"]);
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

test("a list that begins with days, or is far shorter than the one beside it, is a list of its own", async () => {
  const file = paid(7, 3);
  const r = await read(file);
  expect(r.ok && r.format === "workbook" && r.lists.map((l) => [l.cells, l.total])).toEqual([["A1:C8", 9], ["E1:G4", 5]]);
  const left = await changed(file, [{ after: "Quay!8:8", rows: [["Gig 9", 50]] }]);
  expect([row(left, "9:9"), cellsIn(left.file, 9)]).toEqual(["9 | Gig 9 | 50 | → 100", ["A9", "B9", "C9"]]);
});

test("rows go in over a list's own total where the list beside it goes on, and that total alone moves down", async () => {
  for (const [left, right] of [[6, 3], [4, 4]] as const) {
    const r = await changed(paid(left, right), [{ into: "Quay!E1", rows: [{ Day: { date: "2027-05-01" }, Paid: 9 }, { Day: { date: "2027-05-02" }, Paid: 8 }] }]);
    const cells = await read(r.file, { part: "Quay" });
    if (!cells.ok || cells.format !== "workbook") throw new Error("unread");
    const formula = (cell: string): string | null | undefined => cells.cells.find((c) => c.cell === cell)?.formula;
    expect([formula(`G${right + 2}`), formula(`G${right + 3}`), formula(`G${right + 4}`), formula(`C${left + 2}`)]).toEqual([`=F${right + 2}*3`, `=F${right + 3}*3`, `=SUM(G2:G${right + 3})`, `=SUM(C2:C${left + 1})`]);
  }
});

test("a total counts the new row where the other list's total stands beside the row it goes under", async () => {
  const r = await changed(paid(5, 4), [{ after: "Quay!6:6", rows: [["Gig 9", 50]] }]);
  expect(r.changes.find((c) => c.cells === "C8")?.now).toMatch(/^C8: =SUM\(C2:C7\)/u);
});

test("a row for one list leaves the other whole for the calls after it", async () => {
  const one = await changed(harbour(5, 5), [{ after: "Quay!3:3", text: "+ |  |  |  |  | Pier 9 | 5" }]);
  const r = await changed(one.file, [{ into: "Quay!A1", rows: [["Gig 4", 50]], once: ["Boat"] }]);
  expect(r.notes.map((n) => n.code)).toEqual(["row_there", "nothing_to_change"]);
});

test("of two rows put in at one place each takes the formulas of its own list", async () => {
  const r = await changed(harbour(5, 5), [{ after: "Quay!3:3", text: "+ | Gig 9 | 50" }, { after: "Quay!3:3", text: "+ |  |  |  |  | Pier 9 | 5" }]);
  expect(r.notes).toEqual([]);
  expect([row(r, "4:4"), row(r, "5:5")]).toEqual(["4 | Gig 9 | 50 | → 100", "5 |  |  |  |  | Pier 9 | 5.00 | → 15.00"]);
});

test("a sort asked for by a line sorts the list whose column it names, and the one beside it stays", async () => {
  for (const text of ["sort by Fee, largest first", "sort rows 2 to 5 by B descending"]) {
    const r = await changed(harbour(4, 4), [{ into: "Quay", text }]);
    const cells = await read(r.file, { part: "Quay!A2:E5" });
    if (!cells.ok || cells.format !== "workbook") throw new Error("unread");
    const column = (col: string): unknown[] => cells.cells.filter((c) => c.cell.startsWith(col) && c.cell !== `${col}1`).map((c) => c.value);
    expect([column("A"), column("E")]).toEqual([["Gig 4", "Gig 3", "Gig 2", "Gig 1"], ["Pier 1", "Pier 2", "Pier 3", "Pier 4"]]);
  }
});
