// Rows for one of two lists that stand side by side: only the list a row goes into gets its formulas, looks and rules.
import { expect, test } from "vitest";
import { change, compare, forget, read, type BookChanged, type BookEdit } from "../index.ts";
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

const BOATS: readonly (readonly Given[])[] = [["Boat", "Fee"], ["Gig", 300], ["Punt", 100], ["Raft", 200], ["Skiff", 50]];
/** Four boats and their fees, and from the column `gap` further on what stands beside them. */
const moored = (gap: number, ...more: readonly (readonly Given[])[]): Uint8Array =>
  book([{ name: "Quay", rows: Array.from({ length: Math.max(5, ...more.map((column) => column.length)) }, (_, k): Given[] => [...(BOATS[k] ?? [null, null]), ...more.flatMap((column) => [...Array<null>(gap).fill(null), column[k] ?? null])]) }]);
const wrote = async (file: Uint8Array, edit: BookEdit): Promise<Uint8Array> => (await changed(file, [edit])).file;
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

test("a list of one column has its own total, and stands beside the list whose rows go in over theirs", async () => {
  const file = book([{ name: "Quay", rows: [["Boat", "Fee", null, "Spent"], ["Gig", 300, null, 4], ["Punt", 100, null, 3], ["Total", { f: "SUM(B2:B3)", v: 400 }, null, { f: "SUM(D2:D3)", v: 7 }]] }]);
  const r = await changed(file, [{ rows: [["Dory", 70]], into: "Quay!A1" }]);
  const cells = await read(r.file);
  if (!cells.ok || cells.format !== "workbook") throw new Error("unread");
  expect(cells.lists.map((l) => [l.cells, l.total])).toEqual([["A1:B4", 5], ["D1:D3", 4]]);
  expect(cells.cells.filter((c) => c.formula !== null).map((c) => [c.cell, c.formula, c.value])).toEqual([["D4", "=SUM(D2:D3)", 7], ["B5", "=SUM(B2:B4)", 470]]);
});

test("a table laid out with empty columns between its own is one list, and so is one whose rows read each other's", async () => {
  expect(await lists(moored(1, ["Paid", 1, 2, 3, 4], ["Left", 5, 6, 7, 8]))).toEqual(["A1:F5"]);
  expect(await lists(moored(1, ["Twice", ...[2, 3, 4, 5].map((row) => ({ f: `B${row}*2`, v: 0 }))]))).toEqual(["A1:D5"]);
});

test("columns that something takes together are one list past an empty column: a sort of the one would make it say another thing", async () => {
  const beside = (after = "", names = "", other: Given = null): Uint8Array =>
    book([
      { name: "Quay", rows: [["Boat", "Fee", null, "Status"], ["Gig", 300, null, "open"], ["Punt", 100, null, "paid"], ["Raft", 200, null, "open"], ["Skiff", 50, null, "late"]], after },
      { name: "Sum", rows: [["All", other]] },
    ], names);
  const rule = (formula: string): string => `<conditionalFormatting sqref="A2:D5"><cfRule type="expression" priority="1"><formula>${formula}</formula></cfRule></conditionalFormatting>`;
  for (const file of [
    beside('<autoFilter ref="A1:D5"/>'),
    beside(rule('$D2="open"')),
    beside("", '<definedName name="Dues">Quay!$A$2:$D$5</definedName>'),
    beside("", "", { f: 'VLOOKUP("Skiff",Quay!A2:D5,4,FALSE)', v: "late" }),
    beside("", "", { f: 'SUMIF(Quay!D2:D5,"open",Quay!B2:B5)', v: 500 }),
    beside("", "", { f: 'INDEX(Quay!D2:D5,MATCH("Skiff",Quay!A2:A5,0))', v: "late" }),
  ]) {
    expect(await lists(file)).toEqual(["A1:D5"]);
    const sorted = await changed(file, [{ sort: "Quay!A1", by: "Fee" }]);
    expect(await columnOf(sorted.file, "D")).toEqual(["Status", "late", "paid", "open", "open"]);
  }
  // Each by itself, or all of them for every row alike, says nothing of the rows.
  for (const file of [beside("", "", { f: "SUM(Quay!B2:B5)+COUNTA(Quay!D2:D5)", v: 654 }), beside("", "", { f: 'SUMIF(Quay!A2:A5,"Gig",Quay!B2:B5)-COUNTIF(Quay!D2:D5,"open")', v: 298 }), beside(rule("MOD(ROW(),2)=0"))]) {
    expect(await lists(file)).toEqual(["A1:B5", "D1:D5"]);
  }
});

test("a name given to a range over both ties its columns for the next call, whether the file is held or read anew", async () => {
  const file = moored(1, ["Item", "Rope", "Oar", "Bell", "Lamp", "Sail", "Mast"]);
  await read(file);
  const named = await wrote(file, { name: "Dues", refers: "Quay!A2:D7" });
  const next = async (): Promise<unknown> => (await wrote(named, { after: "Quay!7:7", text: "+ | Dory | 70" })).length > 0;
  expect(await next()).toBe(true);
  forget();
  expect(await next()).toBe(true);
});

test("rows by their headings go into the list of a sheet that has them", async () => {
  const r = await changed(moored(1, ["Item", "Rope", "Oar", "Bell", "Lamp"]), [{ rows: [{ Boat: "Dory", Fee: 70 }], into: "Quay" }]);
  expect(r.changes.map((c) => [c.kind, c.now])).toEqual([["added", "6 | Dory | 70"]]);
});
