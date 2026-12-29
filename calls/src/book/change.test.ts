// What change does to a workbook a program holds as bytes: the cells, rows and sheets asked for, everything that
// follows from them, and nothing else.
import { expect, test } from "vitest";
import { change, compare, read, type BookChanged, type BookEdit, type ChangeOptions, type Refused } from "../index.ts";
import { book, BOLD, DAY, MONEY, OPEN, partsOf, withLink, type Given, type SheetGiven } from "../testing/book.ts";
import { over, related } from "../testing/over.ts";

const BY: ChangeOptions = { author: "Ann Teal", now: new Date("2027-03-02T09:00:00Z") };
async function wrote(file: Uint8Array, edits: readonly BookEdit[], more: Partial<ChangeOptions> = {}, by = BY): Promise<BookChanged> {
  const r = await change(file, edits, { ...by, ...more });
  if (!r.ok || r.format !== "workbook") throw new Error(JSON.stringify(r));
  return r;
}
async function changed(file: Uint8Array, edits: readonly BookEdit[], more: Partial<ChangeOptions> = {}, by = BY): Promise<BookChanged> {
  const r = await wrote(file, edits, more, by);
  // Whoever holds the two files against each other gets the same list, by the same ids.
  const again = await compare(file, r.file);
  if (!again.ok) throw new Error(JSON.stringify(again));
  expect(r.changes.map((c) => c.id)).toEqual(again.changes.map((c) => c.id));
  return r;
}
async function refused(file: Uint8Array, edits: readonly BookEdit[]): Promise<Refused> {
  const r = await change(file, edits, BY);
  if (r.ok) throw new Error(JSON.stringify(r.changes));
  return r;
}
/** Each change as its cells, its texts and the edit that asked for it. */
const told = (r: BookChanged): unknown[] =>
  r.changes.map((c) => [c.kind, c.sheet === null ? c.line : `${c.sheet}!${c.cells ?? ""}`, c.was, c.now, c.followed ?? c.edit]);
async function valuesOf(file: Uint8Array): Promise<Record<string, unknown>> {
  const r = await read(file);
  if (!r.ok || r.format !== "workbook") throw new Error(JSON.stringify(r));
  return Object.fromEntries(r.cells.map((c) => [`${c.sheet}!${c.cell}`, c.value]));
}

const HIRES: SheetGiven = {
  name: "Hires",
  before: '<cols><col min="2" max="2" width="12" customWidth="1"/></cols>',
  rows: [
    [{ v: "Boat", s: BOLD }, { v: "Day", s: BOLD }, { v: "Fee", s: BOLD }, { v: "Twice", s: BOLD }],
    ["Gig 1", { v: 46480, s: DAY }, { v: 27, s: MONEY }, { f: "C2*2", v: 54 }],
    ["Gig 4", { v: 46481, s: DAY }, { v: 30, s: MONEY }, { f: "C3*2", v: 60 }],
    ["Punt", { v: 46482, s: DAY }, { v: 12, s: MONEY }, { f: "C4*2", v: 24 }],
    ["Total", null, { f: "SUM(C2:C4)", v: 69, s: MONEY }],
  ],
};
const DUES: SheetGiven = { name: "Dues", rows: [["Hires", { f: "Hires!C5", v: 69 }], ["Quay", 10], ["All", { f: "SUM(B1:B2)", v: 79 }]] };
const hires = book([HIRES, DUES]);

test("an edit that asks for what is there gives back the bytes given and says so", async () => {
  const r = await changed(hires, [{ cell: "Hires!A2", value: "Gig 1" }, { line: "Hires!3:3", text: "3 | Gig 4 | 2027-04-04 | 30.00 | → 60" }]);
  expect(r.file).toBe(hires);
  expect(r.notes.map((n) => [n.code, n.said])).toEqual([0, 1].map((k) => ["nothing_to_change", `Edit ${k} changed nothing: the file has already what it asks for.`]));
});

test.each<[string, BookEdit, BookEdit]>([
  ["by address", { cell: "Hires!C2", value: 1 }, { cell: "Hires!C2", value: 2 }],
  ["by a row and by address", { line: "Hires!2:2", text: "2 | Gig 1 | 2027-04-09 | 5 | → 54" }, { cell: "Hires!C2", value: 2 }],
  ["among several cells", { cells: "Hires!C2:C3", values: [[1], [2]] }, { cell: "Hires!C2", value: 2 }],
])("a cell written twice in a call, %s, is refused by one code", async (_, first, second) => {
  expect((await refused(hires, [first, second])).refused.map((x) => x.code)).toEqual(["cell_twice"]);
});

test("a formula with no result in the file gets one as soon as what it reads can be worked out", async () => {
  const file = book([{ name: "Fees", rows: [["Fee", "Third"], [{ f: 'WEBSERVICE("fee")' }, { f: "ROUND(A2/3,2)" }]] }]);
  // A file without any result is compared by what its cells say, so the two lists differ here.
  const r = await wrote(file, [{ cell: "Fees!A2", value: 6 }]);
  expect([told(r).at(-1), r.notes]).toEqual([["text", "Fees!B2", "B2: =ROUND(A2/3,2) →", "B2: =ROUND(A2/3,2) → 2", true], []]);
});

test("a list that a pivot table counts takes rows in and out: what it counts goes with the list, and Excel is asked to bring it up to date", async () => {
  const pivot = { name: "Fees", at: "A3:B6", sheet: "Hires", counts: "A1:C4", fields: ["Boat", "Day", "Fee"] };
  const sums: SheetGiven = { name: "Sums", rows: [["Fees"], [null], ["Boat", "Fee"], ["Gig 1", 27], ["Gig 4", 30], ["All", 57]], pivot };
  const file = book([{ name: "Hires", rows: [["Boat", "Day", "Fee"], ["Gig 1", 1, 27], ["Gig 4", 2, 30], ["Punt", 3, 12]] }, sums]);
  const cache = (f: Uint8Array): string => partsOf(f).get("/xl/pivotCache/pivotCacheDefinition1.xml") ?? "";
  const after = async (...edits: readonly BookEdit[]): Promise<readonly [string | undefined, boolean, readonly string[]]> => {
    const r = await changed(file, edits);
    return [/<worksheetSource ref="([^"]*)"/u.exec(cache(r.file))?.[1], / refreshOnLoad="1"/u.test(cache(r.file)), r.notes.map((n) => n.code)];
  };
  expect(await after({ rows: [{ Boat: "Gig 7", Day: 4, Fee: 9 }], into: "Hires" })).toEqual(["A1:C5", true, ["pivot_older"]]);
  expect(await after({ after: "Hires!2:2", text: "+ | Gig 2 | 4 | 9" })).toEqual(["A1:C5", true, ["pivot_older"]]);
  expect(await after({ remove: "Hires!3:3" })).toEqual(["A1:C3", true, ["pivot_older"]]);
  expect(await after({ cell: "Hires!C2", value: 28 })).toEqual(["A1:C4", true, ["pivot_older"]]);
  expect(await after({ cell: "Hires!E9", value: 1 })).toEqual(["A1:C4", false, []]);
  const read1 = await read((await changed(file, [{ cell: "Hires!C2", value: 28 }])).file);
  if (!read1.ok || read1.format !== "workbook") throw new Error();
  expect(read1.facts.pivots).toEqual([{ name: "Fees", sheet: "Sums", cells: "A3:B6", counts: "Hires!A1:C4", older: true }]);
  expect((await refused(file, [{ remove: "Hires!C:C" }])).refused[0]?.code).toBe("kept_part_refers");
  // What it shows is its own, also a cell it leaves empty, and the refusal says where the list stands.
  const blank = book([{ name: "Hires", rows: [["Boat", "Day", "Fee"], ["Gig 1", 1, 27]] }, { ...sums, rows: [...sums.rows.slice(0, 5), []] }]);
  for (const [of, cell] of [[file, "Sums!B4"], [blank, "Sums!B6"]] as const) expect((await refused(of, [{ cell, value: 1 }])).refused[0]).toMatchObject({ code: "read_only_cell", said: expect.stringContaining("Hires!A1:C4") });
});

test("on a protected sheet the cells its owner left open are written and nothing else, and its formulas are worked out", async () => {
  const cols = '<cols><col min="4" max="4" width="9" style="4" customWidth="1"/></cols>';
  const berths: SheetGiven = { name: "Berths", before: cols, rows: [["Berth", "Metres", "Twice"], ["B1", { v: 8, s: OPEN }, { f: "B2*2", v: 16 }]], after: '<sheetProtection sheet="1"/><protectedRanges><protectedRange name="more" sqref="F1:F3"/></protectedRanges>' };
  const file = book([berths]);
  const r = await changed(file, [{ cell: "Berths!B2", value: 9 }, { cell: "Berths!D7", value: "yes" }, { cell: "Berths!F2", value: 1 }]);
  expect(told(r)).toEqual([
    ["text", "Berths!B2", "B2: 8", "B2: 9", 0],
    ["text", "Berths!C2", "C2: =B2*2 → 16", "C2: =B2*2 → 18", true],
    ["added", "Berths!F2", null, "F2: 1", 2],
    ["added", "Berths!D7", null, "D7: yes", 1],
  ]);
  const locked: BookEdit[] = [{ cell: "Berths!A2", value: "B9" }, { cell: "Berths!C2", formula: "=1" }, { remove: "Berths!2:2" }, { into: "Berths", text: "B2: bold", part: "looks" }];
  for (const edit of locked) {
    const [no] = (await refused(file, [edit])).refused;
    expect([no?.edit, no?.code]).toEqual([0, "protected_sheet"]);
    expect(no?.said).toContain("F1:F3, B2");
  }
  for (const edit of [{ hide: "Berths!C:C" }, { height: 30, of: "Berths!2:2" }] satisfies BookEdit[]) expect((await refused(file, [edit])).refused[0]?.code).toBe("protected_sheet");
});

test("a row goes in where a formula names a sheet that is not there, and where a name means the sheet that uses it", async () => {
  const names = '<definedName name="Mine">!$B$1</definedName>';
  const file = book([{ name: "Fees", rows: [["Rate", 3], [], ["Boat", "Fee", "Old", "All"], ["Gig", 2, { f: "B4+Lost!A9", v: 5 }, { f: "B4*Mine", v: 6 }], ["Punt", 4, { f: "B5+Lost!A9", v: 7 }, { f: "B5*Mine", v: 12 }]] }], names);
  const r = await changed(file, [{ after: "Fees!4:4", rows: [["Skiff", 5]] }]);
  expect(r.changes.map((c) => c.now)).toEqual(["5 | Skiff | 5 | → #REF! | → 15"]);
  expect(await valuesOf(r.file)).toMatchObject({ "Fees!C4": 5, "Fees!C6": 7, "Fees!D6": 12 });
  expect(await valuesOf((await changed(file, [{ cell: "Fees!B1", value: 10 }])).file)).toMatchObject({ "Fees!D4": 20, "Fees!D5": 40 });
});

const LINKED = withLink(book([{ name: "Fees", rows: [[10, { f: "A1*[1]Rates!$B$2", v: 15 }, { f: "SUM([1]Rates!B2:B9)*A1", v: 35 }, { f: "A1*[1]!Dues", v: 20 }, { f: "A1*Rate", v: 15 }]] }], '<definedName name="Rate">[1]Rates!$B$2</definedName>'), { file: "Rates.xlsx", sheets: { Rates: { B2: 1.5, B3: 2 } }, names: { Dues: "Rates!$B$3" } });
const RATES = book([{ name: "Rates", rows: [["Kind", "Rate"], ["Gig", 3], ["Punt", 4], ["Skiff", { f: "B2*2", v: 6 }]] }], '<definedName name="Dues">Rates!$B$3</definedName>');

test("another workbook handed in is remembered as it is now, and the formulas that read it follow", async () => {
  const books = { "Rates.xlsx": RATES };
  const r = await changed(LINKED, [], { books }, { author: "Ann Teal" });
  expect(r.changes.map((c) => [c.cells, c.holds[0]?.value, c.followed])).toEqual([["B1", 30, true], ["C1", 130, true], ["D1", 40, true], ["E1", 30, true]]);
  expect(partsOf(r.file).get("/xl/externalLinks/externalLink1.xml")).toContain('<row r="4"><cell r="B4"><v>6</v></cell></row>');
  expect((await changed(r.file, [], { books }, { author: "Ann Teal" })).file).toEqual(r.file);
  const made = await changed(book([{ name: "Fees", rows: [[10]] }]), [{ cell: "Fees!B1", formula: '=A1*VLOOKUP("Punt",[Rates.xlsx]Rates!A:B,2,FALSE)' }], { books });
  expect(made.changes.map((c) => [c.cells, c.edit, c.holds[0]?.value])).toEqual([["B1", 0, 40]]);
  // The next call knows them with no workbook handed in.
  expect(await valuesOf((await changed(made.file, [{ cell: "Fees!A1", value: 20 }])).file)).toMatchObject({ "Fees!B1": 80 });
});

const runs = (form: (row: number) => string, values = [4, 11, 13]): Uint8Array =>
  book([{ name: "Fees", rows: [["Boat", "Fee", "So far"], ...[4, 7, 2].map((fee, k): Given[] => [`Gig ${k}`, fee, { f: form(k + 2), v: values[k] ?? 0 }])] }]);
const thirds = async (r: BookChanged): Promise<unknown[]> => {
  const read_ = await read(r.file);
  return read_.ok && read_.format === "workbook" ? read_.cells.filter((c) => c.cell.startsWith("C") && c.cell !== "C1").map((c) => [c.formula, c.value]) : [];
};

test("a running total ends in its own row, wherever a row goes into its list", async () => {
  const file = runs((row) => `SUM(B$2:B${row})`);
  expect(await thirds(await changed(file, [{ into: "Fees", rows: [["Yawl", 1]] }]))).toEqual([["=SUM(B$2:B2)", 4], ["=SUM(B$2:B3)", 11], ["=SUM(B$2:B4)", 13], ["=SUM(B$2:B5)", 14]]);
  expect(await thirds(await changed(file, [{ after: "Fees!1:1", rows: [["Yawl", 1]] }]))).toEqual([["=SUM(B$2:B2)", 1], ["=SUM(B$2:B3)", 5], ["=SUM(B$2:B4)", 12], ["=SUM(B$2:B5)", 14]]);
  const left = await changed(runs((row) => `SUM(B${row}:B$4)`, [13, 9, 2]), [{ into: "Fees", rows: [["Yawl", 1]] }]);
  expect(await thirds(left)).toEqual([["=SUM(B2:B$5)", 14], ["=SUM(B3:B$5)", 10], ["=SUM(B4:B$5)", 3], ["=SUM(B5:B$5)", 1]]);
});

test("a row first in its list opens a balance as the first one did, and one between two days takes the growth since the one above it", async () => {
  const balance = await changed(runs((row) => (row === 2 ? "B2" : `C${row - 1}+B${row}`)), [{ after: "Fees!1:1", rows: [["Yawl", 1]] }]);
  expect((await thirds(balance))[0]).toEqual(["=B2", 1]);
  expect(balance.notes.map((n) => [n.code, n.said.includes("=C2+B3")])).toEqual([["reads_past", true]]);
  const days = book([{ name: "Fees", rows: [["Day", "In", "More"], [1, 5], [2, 6, { f: "B3-B2", v: 1 }], [3, 9, { f: "B4-B3", v: 3 }]] }]);
  const r = await changed(days, [{ after: "Fees!2:2", rows: [[1.5, 8]] }]);
  expect([(await thirds(r))[0], r.notes.map((n) => n.code)]).toEqual([["=B3-B2", 3], ["reads_past"]]);
});

test("rows go above a sum that no word names as one, and into a table beside which something stands", async () => {
  const sum = await changed(book([{ name: "Fees", rows: [["Boat", "Fee"], ["Gig", 4], ["Punt", 7], [null, { f: "SUM(B2:B3)", v: 11 }]] }]), [{ into: "Fees", rows: [["Skiff", 5]] }]);
  expect(await valuesOf(sum.file)).toMatchObject({ "Fees!A4": "Skiff", "Fees!B5": 16 });
  const twice = (v: number): Given => ({ f: "Boats[[#This Row],[Fee]]*2", v });
  const table = book([{ name: "Fees", rows: [["Boat", "Fee", "Twice"], ["Gig", 4, twice(8)], ["Punt", 7, twice(14)], [null, null, null, null, "note"]], table: { name: "Boats", ref: "A1:C3", columns: ["Boat", "Fee", "Twice"] } }]);
  const r = await changed(table, [{ into: "Boats", rows: [["Yawl", 1]] }]);
  expect(await valuesOf(r.file)).toMatchObject({ "Fees!A4": "Yawl", "Fees!C4": 2, "Fees!E4": "note" });
});

test("a name for a formula of the day says the day of the call", async () => {
  const file = book([{ name: "Loft", rows: [[1, { f: "Due", v: 5 }]] }], '<definedName name="Due">TODAY()+2</definedName>');
  expect(await valuesOf((await changed(file, [{ cell: "Loft!A1", value: 2 }], { timeZone: "UTC" })).file)).toMatchObject({ "Loft!B1": 46450 });
});

const invoices = book([{ name: "Dues", rows: [["Invoice no.", "Boat", "Due", "Fee"], ["A-1", "Gig", { v: 46480, s: DAY }, 27], ["A-2", "Punt", { v: 46481, s: DAY }, 30], ["a-1", "Gig", null, 25], ["A-3", "Dory", null, 9], ["All", null, null, { f: "SUM(D2:D5)", v: 91 }]] }]);

test("a row that a list has already is not added again, and the answer says where it is and what differs", async () => {
  const rows = [["A-2", "Punt", { date: "2027-04-04" }, 31], ["A-4", "Yawl", null, 7], ["A-4", "Yawl", null, 7]];
  const r = await changed(invoices, [{ rows, into: "Dues", once: ["Invoice no."] }]);
  expect(await valuesOf(r.file)).toMatchObject({ "Dues!A6": "A-4", "Dues!D6": 7, "Dues!D7": 98 });
  expect(r.notes.map((n) => [n.code, n.line, n.said])).toEqual([
    ["row_there", "Dues!3:3", "Row 0 of `rows` is in the list already, as row 3, and was not added. The two differ: Fee: 31 given, 30 there."],
    ["row_there", null, "Row 2 of `rows` is row 1 of the same `rows` again, and was not added."],
  ]);
  const none = await changed(invoices, [{ rows: [["A-3"]], into: "Dues", once: ["Invoice no."] }]);
  expect([none.file, none.notes.map((n) => n.code)]).toEqual([invoices, ["row_there", "nothing_to_change"]]);
  expect((await refused(invoices, [{ rows, into: "Dues", once: ["Number"] }])).refused[0]?.code).toBe("heading_unknown");
});

test("rows that are one before them again are taken out, and what only they held is named", async () => {
  const r = await changed(invoices, [{ removeDoubles: "Dues", by: ["Invoice no."] }]);
  expect(await valuesOf(r.file)).toMatchObject({ "Dues!A4": "A-3", "Dues!D5": 66 });
  expect(r.notes.map((n) => [n.code, n.line, n.said])).toEqual([["double_removed", "Dues!4:4", "Row 4 was row 2 again and is taken out. Only it held Fee: 25 (27 in row 2)."]]);
  expect((await changed(invoices, [{ removeDoubles: "Dues" }])).changes).toEqual([]);
});

const shop = book(
  [
    { name: "Dues", rows: [["No.", "Boat", "Fee", "Twice"], ["A-1", "Gig", 27, { f: "C2*2", v: 54 }], ["A-2", "Punt", 30, { f: "C3*2", v: 60 }], ["A-3", "Dory", 9, { f: "C4*2", v: 18 }], [], ["All", null, { f: "SUM(C2:C4)", v: 66 }, { f: "SUM(D2:D4)*Rate", v: 13.2 }]] },
    { name: "Quay", rows: [["Gig"], ["Punt"], [{ f: "Dues!C2", v: 27 }]] },
  ],
  '<definedName name="Rate">0.1</definedName>',
);

test("what a person does in a window is an edit too, and is told as that edit's", async () => {
  const one = async (edit: BookEdit): Promise<unknown[]> => (await changed(shop, [edit])).changes.filter((c) => c.edit === 0).map((c) => [c.part, c.was, c.now]);
  expect((await valuesOf((await changed(shop, [{ sort: "Dues", by: { heading: "Fee", descending: true } }])).file))["Dues!A2"]).toBe("A-2");
  expect((await valuesOf((await changed(shop, [{ sort: "Dues", by: ["Boat"] }])).file))["Dues!D2"]).toBe(18);
  expect(await one({ hide: "Quay" })).toEqual([["sheets", "Quay", "Quay · hidden"]]);
  expect(await one({ hide: "Dues!C:D" })).toEqual([["looks", "C:D: shown", "C:D: hidden"]]);
  expect(await one({ freeze: "Dues!B2" })).toEqual([["sheets", "Dues", "Dues · frozen at B2"]]);
  expect(await one({ width: 22, of: "Dues!B:B" })).toEqual([["looks", "widths: B 9.14", "widths: B 22"]]);
  expect(await one({ height: 30, of: "Dues!2:3" })).toEqual([["looks", "heights: 2:3 fit", "heights: 2:3 30"]]);
  expect(await one({ filter: "Dues" })).toEqual([["looks", null, "A1:D4: filter"]]);
  expect(await one({ choices: ["Gig", "Punt"], of: "Dues!B2:B4" })).toEqual([["rules", null, "validation B2:B4: takes one of: Gig, Punt"]]);
  expect(await one({ table: "Fees", over: "Dues!A1:D4" })).toEqual([["names", null, "table Fees: Dues!A1:D4"]]);
  const order = await read((await changed(shop, [{ moveSheet: "Quay", after: null }])).file);
  expect(order.ok && order.format === "workbook" ? order.sheets.map((s) => s.name) : order).toEqual(["Quay", "Dues"]);
  expect((await refused(shop, [{ choices: ["Gig, large"], of: "Dues!B2" }])).refused[0]?.code).toBe("choices_unheld");
});

test("a name is given, changed and taken out, and the formulas that read it follow", async () => {
  const r = await changed(shop, [{ name: "Rate", refers: "=0.5" }, { name: "Fees", refers: "Dues!C2:C4" }, { cell: "Dues!F1", formula: "=MAX(Fees)" }]);
  expect(await valuesOf(r.file)).toMatchObject({ "Dues!D6": 66, "Dues!F1": 30 });
  expect(r.changes.filter((c) => c.part === "names").map((c) => [c.edit, c.was, c.now])).toEqual([[0, "Rate: 0.1", "Rate: 0.5"], [1, null, "Fees: Dues!$C$2:$C$4"]]);
  const codes = async (edit: BookEdit): Promise<string | undefined> => (await refused(shop, [edit])).refused[0]?.code;
  expect([await codes({ name: "Rate", refers: null }), await codes({ name: "A1", refers: "=1" }), await codes({ name: "Fee", refers: "C2" })]).toEqual(["name_used", "name_unfit", "formula_invalid"]);
});

test("cells are copied with their formulas by distance and with their looks", async () => {
  const copy = await changed(shop, [{ copy: "Dues!C2:D2", to: "Quay!C5" }]);
  expect(told(copy).map((c) => (c as unknown[])[3])).toEqual(["C5: 27", "D5: =C5*2 → 54"]);
});

test("a name stands for what Excel reads, and a formula that uses it spills and follows as it would by itself", async () => {
  const codes = async (refers: string): Promise<string | undefined> => (await refused(shop, [{ name: "Rate", refers }])).refused[0]?.code;
  expect([await codes("=1+"), await codes("=1 2"), await codes("=Dues!B2:"), await codes("=FOO(1)")]).toEqual(["formula_invalid", "formula_invalid", "formula_invalid", "formula_invalid"]);
  const r = await changed(shop, [{ name: "Fees", refers: "=Dues!C2:C4" }, { name: "Ranked", refers: "=SORT(Dues!C2:C4)" }, { name: "Double", refers: "=Fees*2" }, { cell: "Quay!F1", formula: "=Ranked" }, { cell: "Quay!G1", formula: "=SUM(Double)" }]);
  expect(partsOf(r.file).get("/xl/workbook.xml")).toContain(">Dues!$C$2:$C$4</definedName>");
  expect(await valuesOf(r.file)).toMatchObject({ "Quay!F1": 9, "Quay!F2": 27, "Quay!F3": 30, "Quay!G1": 132 });
  expect(await valuesOf((await changed(r.file, [{ name: "Fees", refers: "Dues!C2:C3" }])).file)).toMatchObject({ "Quay!G1": 114 });
  const lot = await changed(shop, [{ name: "Lot", refers: "Quay!A1:A2" }]);
  const ruled = over(lot.file, { "/xl/worksheets/sheet1.xml": (xml) => xml.replace("</sheetData>", '</sheetData><dataValidations count="1"><dataValidation type="list" sqref="B2"><formula1>Lot</formula1></dataValidation></dataValidations>') });
  expect((await refused(ruled, [{ name: "Lot", refers: null }])).refused[0]?.code).toBe("name_used");
});

test.each<[string, BookEdit, string]>([
  ["a value", { cell: "Stock!A3", value: "Quill" }, "Stock!2:2"],
  ["a comment", { cell: "Stock!A3", comment: "Quill" }, "note:Stock!A2"],
  ["a look", { into: "Stock", part: "looks", text: "A3: bold" }, "looks:Stock!A2"],
])("%s in a list that the same call sorts is told where its row went, with the edit that asked for it", async (_, edit, line) => {
  const file = book([{ name: "Stock", rows: [["Part", "Count"], ["Bolt", 30], ["Nut", 24], ["Pin", 27]] }]);
  for (const edits of [[edit, { into: "Stock", text: "sort by Count" }], [{ into: "Stock", text: "sort by Count" }, edit]] as const) {
    const r = await changed(file, edits);
    expect(r.changes.find((c) => c.line === line)?.edit).toBe(edits.indexOf(edit as never));
    expect(r.notes).toEqual([]);
  }
});

test("a sheet with a button takes rows where they do not move it, and another name", async () => {
  const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const DRAWING = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
  const corner = (name: string, row: number): string => `<${name}><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></${name}>`;
  const button = `<controls xmlns:r="${R}" xmlns:xdr="${DRAWING}"><control shapeId="1025" r:id="rIdB" name="Go"><controlPr linkedCell="$E$1"><anchor>${corner("from", 0)}${corner("to", 1)}</anchor></controlPr></control></controls>`;
  const file = over(book([{ name: "Dues", rows: [["Boat", "Fee"], ["Gig", 1], ["Punt", 2]] }]), {
    "/xl/worksheets/sheet1.xml": (xml) => xml.replace("</worksheet>", `${button}</worksheet>`),
    "/xl/worksheets/_rels/sheet1.xml.rels": related(`<Relationship Id="rIdB" Type="${R}/ctrlProp" Target="../ctrlProps/ctrlProp1.xml"/>`),
    "/xl/ctrlProps/ctrlProp1.xml": '<formControlPr xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" objectType="Button"/>',
  });
  expect((await changed(file, [{ rows: [["Yawl", 3]], into: "Dues" }])).changes.map((c) => c.cells)).toEqual(["4:4"]);
  expect((await changed(file, [{ into: "Dues", text: "insert 1 row after 2" }])).moved).toHaveLength(1);
  expect((await changed(file, [{ renameSheet: "Dues", to: "Fees" }])).changes).toHaveLength(1);
  const not = (await refused(file, [{ into: "Dues", text: "insert 1 row before 2" }])).refused[0];
  expect([not?.code, not?.said]).toEqual(["kept_part_refers", expect.stringMatching(/from 3 on/u)]);
});

test.each<[string, BookEdit[], [string, string | null][]]>([
  ["the cells of a row that the call puts in", [{ rows: [["Tern", 1, "x"]], after: "Hires!4:4" }, { cell: "Hires!A6", value: "Reed" }, { cell: "Hires!C6", value: "Sedge" }], [["added", "5:5"], ["added", "7:7"]]],
  ["two blocks of new rows", [{ cells: "Hires!A5:A6", values: [["Tern"], ["Osier"]] }, { cells: "Hires!C5:C6", values: [["Punt"], ["Dory"]] }], [["added", "5:5"], ["added", "6:6"]]],
])("what several edits wrote in one row or column that is new is one change, and none of them has lost its words: %s", async (_, edits, told) => {
  const file = book([{ name: "Hires", rows: [["Boat", "Days", "Note"], ["Gig 1", 12, "paid"], ["Gig 2", 27, "leaks"], ["Gig 3", 30, "new"]] }]);
  const r = await changed(file, edits);
  expect(r.changes.map((c) => [c.kind, c.cells])).toEqual(told);
});

