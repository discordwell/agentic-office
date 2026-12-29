// What change does to a workbook a program holds as bytes: the cells, rows and sheets asked for, everything that
// follows from them, and nothing else.
import { expect, test } from "vitest";
import { change, compare, read, type BookChanged, type BookEdit, type ChangeOptions, type Refused } from "../index.ts";
import { book, BOLD, DAY, MONEY, OPEN, partsOf, withChart, withLink, type Given, type SheetGiven } from "../testing/book.ts";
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

test("rows put in under a list's heading and under its last row at once are all in its total", async () => {
  const r = await changed(hires, [{ after: "Hires!1:1", rows: [["Skiff", 46479, 1]] }, { after: "Hires!4:4", rows: [["Yawl", 46483, 2]] }]);
  expect(told(r).filter((c) => /!(?:C7|B1)$/u.test(String((c as unknown[])[1])))).toEqual([
    ["text", "Hires!C7", "C5: =SUM(C2:C4) → 69.00", "C7: =SUM(C2:C6) → 72.00", true],
    ["text", "Dues!B1", "B1: =Hires!C5 → 69", "B1: =Hires!C7 → 72", true],
  ]);
});

test("a row put in right under a section's heading is in the section's total", async () => {
  const costs = book([{ name: "Costs", rows: [["Unit", "Fee"], ["Wages"], ["Perch", 10], ["Tench", 20], ["Wages in all", { f: "SUM(B3:B4)", v: 30 }], [], ["Meals"], ["Bleak", 4], ["Chub", 5], ["Meals in all", { f: "SUM(B8:B9)", v: 9 }], ["All", { f: "B5+B10", v: 39 }]] }]);
  const r = await changed(costs, [{ after: "Costs!2:2", rows: [["Roach", 30]] }, { after: "Costs!7:7", rows: [["Dace", 6]] }]);
  expect(told(r).filter((c) => /!B(?:6|12|13)$/u.test(String((c as unknown[])[1]))).map((c) => (c as unknown[])[3])).toEqual(["B6: =SUM(B3:B5) → 60", "B12: =SUM(B9:B11) → 15", "B13: =B6+B12 → 75"]);
});

test("a value by address changes its cell and what is worked out from it, on other sheets too, and no other part", async () => {
  const r = await changed(hires, [{ cell: "Hires!C3", value: 40 }]);
  expect(told(r)).toEqual([
    ["text", "Hires!C3", "C3: 30.00", "C3: 40.00", 0],
    ["text", "Hires!D3", "D3: =C3*2 → 60", "D3: =C3*2 → 80", true],
    ["text", "Hires!C5", "C5: =SUM(C2:C4) → 69.00", "C5: =SUM(C2:C4) → 79.00", true],
    ["text", "Dues!B1", "B1: =Hires!C5 → 69", "B1: =Hires!C5 → 79", true],
    ["text", "Dues!B3", "B3: =SUM(B1:B2) → 79", "B3: =SUM(B1:B2) → 89", true],
  ]);
  expect(r.changes[0]).toMatchObject({ line: "Hires!3:3", held: [{ value: 30 }], holds: [{ value: 40, shown: "40.00" }] });
  const [was, now] = [partsOf(hires), partsOf(r.file)];
  expect([...now].filter(([name, bytes]) => was.get(name) !== bytes).map(([name]) => name).sort()).toEqual(["/xl/worksheets/sheet1.xml", "/xl/worksheets/sheet2.xml"]);
});

test("a line takes back what read gives for it, and a new row stands after the row named", async () => {
  const r = await changed(hires, [
    { line: "Hires!2:2", text: "2 | Gig 1 | 2027-04-09 | 27.00 | → 54" },
    { after: "Hires!2:2", text: "+ | Gig 2 | 2027-04-10 | 5" },
  ]);
  expect(told(r)).toEqual([
    ["text", "Hires!B2", "B2: 2027-04-03", "B2: 2027-04-09", 0],
    ["added", "Hires!3:3", null, "3 | Gig 2 | 2027-04-10 | 5.00 | → 10", 1],
    ["text", "Hires!C6", "C5: =SUM(C2:C4) → 69.00", "C6: =SUM(C2:C5) → 74.00", true],
    ["text", "Dues!B1", "B1: =Hires!C5 → 69", "B1: =Hires!C6 → 74", true],
    ["text", "Dues!B3", "B3: =SUM(B1:B2) → 79", "B3: =SUM(B1:B2) → 84", true],
  ]);
});

test("rows go into a list by its headings, above its total, which counts them", async () => {
  const r = await changed(hires, [{ rows: [{ fee: 8, Boat: "0042" }, ["Tarn", { date: "2027-04-12" }, 3]], into: "Hires" }]);
  expect(await valuesOf(r.file)).toMatchObject({
    "Hires!A5": "0042",
    "Hires!C5": 8,
    "Hires!D5": 16,
    "Hires!B6": { date: "2027-04-12" },
    "Hires!C7": 80,
    "Dues!B3": 90,
  });
  expect(r.changes.filter((c) => c.edit === 0).map((c) => c.cells)).toEqual(["5:5", "6:6"]);
  // The rows under the list's end go with them, as far as the sheet goes.
  expect(r.moved).toEqual([{ sheet: "Hires", axis: "rows", from: 5, count: 1_048_570, to: 7 }]);
});

test("rows put under a table of two rows are rows of it, and what counts its column counts them", async () => {
  const table = { name: "Loans", ref: "A1:B3", columns: ["Boat", "Fee"] };
  const file = book([{ name: "Loans", rows: [["Boat", "Fee", null, { f: "SUM(Loans[Fee])", v: 57 }], ["Gig 1", 27], ["Gig 4", 30]], table }]);
  const r = await changed(file, [{ rows: [{ Boat: "Punt", Fee: 3 }], into: "Loans" }]);
  expect(told(r)).toEqual([
    ["text", "Loans!D1", "D1: =SUM(Loans[Fee]) → 57", "D1: =SUM(Loans[Fee]) → 60", true],
    ["added", "Loans!4:4", null, "4 | Punt | 3", 0],
    ["text", "names:Loans", "table Loans: Loans!A1:B3", "table Loans: Loans!A1:B4", true],
  ]);
});

test("rows go into the empty cells under a list that has another beside it, which stays whole", async () => {
  const file = book([{ name: "Yard", rows: [["Boat", "Fee", null, "Berth", "Metres"], ["Gig 1", { v: 27, s: MONEY }, null, "B1", 8], ["Gig 4", { v: 30, s: MONEY }, null, "B2", 9], ["Punt", { v: 3, s: MONEY }, null, "B3", 9], [null, null, null, "B4", 7]] }]);
  const r = await changed(file, [{ rows: [{ Boat: "Tarn", Fee: 5 }], into: "Yard!A1" }]);
  expect(told(r)).toEqual([
    ["added", "Yard!A5", null, "A5: Tarn", 0],
    ["added", "Yard!B5", null, "B5: 5.00", 0],
  ]);
});

test("moved says where the call itself put each line, also of blank ones and of rows that are alike", async () => {
  const file = book([{ name: "Stock", rows: [["Part", "Count"], ["Bolt", 5], ["Bolt", 5], ["Bolt", 5], ["Nut", 2]] }]);
  expect((await wrote(file, [{ remove: "Stock!2:2" }])).moved.slice(0, 2)).toEqual([
    { sheet: "Stock", axis: "rows", from: 2, count: 1, to: null },
    { sheet: "Stock", axis: "rows", from: 3, count: 1_048_574, to: 2 },
  ]);
  const wider = await wrote(file, [{ into: "Stock", text: "insert 1 column after A" }]);
  expect(wider.moved).toEqual([{ sheet: "Stock", axis: "columns", from: 2, count: 16_382, to: 3 }]);
  expect(told(wider)).toEqual([["added", "Stock!B:B", null, "B:B:", 0]]);
  expect(wider.notes).toEqual([]);
});

test("a row put between rows that add a figure of another block leaves each the cells it named", async () => {
  const both = (k: number, v: number) => [{ f: `B${k - 5}+B${k}`, v }, { f: `C${k - 5}+C${k}`, v: v * 10 }];
  const rows = [
    ["Owed", "Dues", "Hire"], ["Tern", 100, 1000], ["Heron", 200, 2000], ["Teal", 300, 3000], [],
    ["Since", "Dues", "Hire", "Dues in all", "Hire in all"], ["Tern", 1, 10, ...both(7, 101)], ["Heron", 2, 20, ...both(8, 202)], ["Teal", 3, 30, ...both(9, 303)],
  ];
  const berths = book([{ name: "Berths", rows }]);
  const r = await changed(berths, [{ after: "Berths!7:7", rows: [["Wren", 50, 500]] }]);
  const now = await read(r.file);
  expect(now.ok && now.format === "workbook" ? now.cells.flatMap((c) => (c.formula == null ? [] : [[c.cell, c.formula, c.value]])) : now).toEqual([
    ["D7", "=B2+B7", 101], ["E7", "=C2+C7", 1010], ["D8", "=B2+B8", 150], ["E8", "=C2+C8", 1500],
    ["D9", "=B3+B9", 202], ["E9", "=C3+C9", 2020], ["D10", "=B4+B10", 303], ["E10", "=C4+C10", 3030],
  ]);
  expect([r.notes, r.changes.map((c) => c.cells)]).toEqual([[], ["8:8"]]);
});

test("a running total under a row put in keeps its formula, and a note gives the one that goes on from there", async () => {
  const rows = [["Load", "Hods", "So far"], ["a", 30, { f: "B2", v: 30 }], ["b", 12, { f: "C2+B3", v: 42 }], ["c", 45, { f: "C3+B4", v: 87 }], ["d", 8, { f: "C4+B5", v: 95 }]];
  const loads = book([{ name: "Osiers", rows }]);
  const r = await changed(loads, [{ after: "Osiers!3:3", rows: [["late", 5]] }]);
  expect(r.notes).toEqual([
    { code: "reads_past", line: "Osiers!5:5", said: "Osiers!C5 keeps its formula, =C3+B5, which reads past what was put in above it: =C4+B5 goes on from there." },
  ]);
  const on = await changed(r.file, [{ cell: "Osiers!C5", formula: "=C4+B5" }]);
  const sums = await valuesOf(on.file);
  expect([2, 3, 4, 5, 6].map((row) => sums[`Osiers!C${row}`])).toEqual([30, 42, 47, 92, 100]);
});

test("rows, columns and cells go, and sheets are renamed, added and copied, with every formula that reads them", async () => {
  const r = await changed(hires, [
    { remove: "Hires!3:3" },
    { remove: "Dues!A2:B2" },
    { renameSheet: "Dues", to: "Night dues" },
    { addSheet: "May", copyOf: "Hires" },
    { cell: "May!C2", value: 1 },
  ]);
  expect(told(r).slice(0, 5)).toEqual([
    ["text", "Night dues!", "Dues", "Night dues", 2],
    ["added", "May!", null, "May", 3],
    ["removed", "Hires!3:3", "3 | Gig 4 | 2027-04-04 | 30.00 | → 60", null, 0],
    ["text", "Hires!C4", "C5: =SUM(C2:C4) → 69.00", "C4: =SUM(C2:C3) → 39.00", true],
    ["text", "Night dues!B1", "B1: =Hires!C5 → 69", "B1: =Hires!C4 → 39", true],
  ]);
  // Each says where it stood: the row taken out stands nowhere now, and the total stood a row lower.
  expect(r.changes.slice(0, 5).map((c) => [c.oldLine, c.oldCells])).toEqual([
    ["Dues", null],
    [null, null],
    ["Hires!3:3", "3:3"],
    ["Hires!5:5", "C5"],
    ["Dues!B1", "B1"],
  ]);
  expect(r.moved).toEqual([
    { sheet: "Dues", axis: "sheet", to: "Night dues" },
    { sheet: "Hires", axis: "rows", from: 3, count: 1, to: null },
    { sheet: "Hires", axis: "rows", from: 4, count: 1_048_573, to: 3 },
  ]);
  expect(await valuesOf(r.file)).toMatchObject({ "Night dues!B3": 39, "May!C2": 1, "May!C5": 43, "Hires!C4": 39 });
  expect(r.notes).toEqual([]);
});

test("an edit that cannot be made refuses the call, and with allOrNothing false itself alone", async () => {
  const edits: BookEdit[] = [
    { cell: "Hires!C2", value: 1 },
    { cell: "Tarn!A1", value: 1 },
    { rows: [{ Boat: "Gig 9", Berth: 3 }], into: "Hires" },
    { cell: "Hires!C4", formula: "=SUM(C2:C5" },
    { cell: "Hires!C3", formula: "=D3" },
    { cell: "Hires!C2", value: 2 },
    { line: "Hires!9:9", text: "9 | Skiff" },
  ];
  const no = await refused(hires, edits);
  expect(no.refused.map((r) => [r.edit, r.code])).toEqual([[1, "sheet_unknown"], [2, "heading_unknown"], [5, "cell_twice"], [6, "line_unknown"]]);
  const r = await changed(hires, edits, { allOrNothing: false });
  expect(r.refused.map((x) => [x.edit, x.code])).toEqual([[1, "sheet_unknown"], [2, "heading_unknown"], [3, "formula_invalid"], [4, "circular_reference"], [5, "cell_twice"], [6, "line_unknown"]]);
  expect(told(r)[0]).toEqual(["text", "Hires!C2", "C2: 27.00", "C2: 1.00", 0]);
  for (const { said } of [...no.refused, ...r.refused]) expect(said).not.toMatch(/\b(?:save|folder|receipt)\b|\.md\b/u);
});

test("a row of words written whole takes other words in one cell, below new rows too", async () => {
  const file = book([{ name: "Crew", rows: [["Boat", "Skipper", "Berth"], ["Gig", "Ada", "Quay"], ["Punt", "Bea", "Slip"], ["Yawl", "Cy", "Pier"]] }]);
  const row: BookEdit = { line: "Crew!3:3", text: "3 | Punt | Bea Lowe | Slip" };
  expect(told(await changed(file, [row]))).toEqual([["text", "Crew!B3", "B3: Bea", "B3: Bea Lowe", 0]]);
  const below = await changed(file, [{ rows: [["Skiff", "Dee", "Quay"]], after: "Crew!2:2" }, row]);
  expect(told(below)).toEqual([["added", "Crew!3:3", null, "3 | Skiff | Dee | Quay", 0], ["text", "Crew!B4", "B3: Bea", "B4: Bea Lowe", 1]]);
});

test("an edit that asks for what is there gives back the bytes given and says so", async () => {
  const r = await changed(hires, [{ cell: "Hires!A2", value: "Gig 1" }, { line: "Hires!3:3", text: "3 | Gig 4 | 2027-04-04 | 30.00 | → 60" }]);
  expect(r.file).toBe(hires);
  expect(r.notes.map((n) => [n.code, n.said])).toEqual([0, 1].map((k) => ["nothing_to_change", `Edit ${k} changed nothing: the file has already what it asks for.`]));
});

test("a width set by hand stays, and one of the program's own grows with its figure as Excel has it", async () => {
  const file = book([{ name: "Fees", rows: [["Gig", { v: 1, s: MONEY }, { v: 1, s: MONEY }]], before: '<cols><col min="2" max="2" width="4" customWidth="1"/></cols>' }]);
  const edits: BookEdit[] = [{ cells: "Fees!B1:C1", values: [[123456789012, 123456789012]] }];
  const widths = (r: BookChanged): unknown[] => r.changes.filter((c) => c.part === "looks").map((c) => c.now);
  expect(widths(await changed(file, edits))).toEqual([expect.stringMatching(/^widths: C \d+$/u)]);
  expect(widths(await changed(file, edits, { onlyAsked: false }))).toEqual([expect.stringMatching(/^widths: B:C \d+$/u)]);
});

test("a value written over a merge lands in its first cell alone, and one for a covered cell is refused", async () => {
  const file = book([{ name: "Club", rows: [["Dues", null, null], ["Gig 1", 27, 3]], after: '<mergeCells count="1"><mergeCell ref="A1:C1"/></mergeCells>' }]);
  expect(told(await changed(file, [{ cells: "Club!A1:C1", values: [["Fees", null, null]] }]))).toEqual([["text", "Club!A1", "A1: Dues", "A1: Fees", 0]]);
  expect((await refused(file, [{ cell: "Club!B1", value: "x" }])).refused.map((r) => r.code)).toEqual(["in_merged_cell"]);
});

test("a longer list beside a shorter one takes its rows under its own last, with none of the other's formulas", async () => {
  const rows = [
    ["Boat", "Fee", "Twice", null, "Berth", "Metres"],
    ["Gig 1", 27, { f: "B2*2", v: 54 }, null, "B1", 8],
    ["Gig 4", 30, { f: "B3*2", v: 60 }, null, "B2", 9],
    ["Punt", 3, { f: "B4*2", v: 6 }, null, "B3", 9],
    [null, null, null, null, "B4", 7],
  ];
  const file = book([{ name: "Yard", rows }]);
  const long = await changed(file, [{ rows: [{ Berth: "B5", Metres: 6 }], into: "Yard!E2" }]);
  expect(told(long)).toEqual([["added", "Yard!E6:F6", null, "6 |  |  |  |  | B5 | 6", 0]]);
  const short = await changed(file, [{ rows: [{ Boat: "Tarn", Fee: 5 }], into: "Yard!A2" }]);
  expect(await valuesOf(short.file)).toMatchObject({ "Yard!A5": "Tarn", "Yard!C5": 10, "Yard!E5": "B4" });
});

test("a figure beside the headings does not hide the list", async () => {
  const file = book([{ name: "Hires", rows: [["Boat", "Fee", null, 5], ["Gig 1", 27], ["Gig 4", 30], ["Punt", 3]] }]);
  const r = await changed(file, [{ rows: [{ Boat: "Tarn", Fee: 1 }], into: "Hires" }]);
  expect(told(r)).toEqual([["added", "Hires!5:5", null, "5 | Tarn | 1", 0]]);
});

test("formulas whose time ran out have no value and say why", async () => {
  const r = await changed(hires, [{ cell: "Hires!C3", value: 40 }], { limitMs: 0 });
  expect(r.changes.filter((c) => c.empty !== undefined).map((c) => [c.cells, c.empty?.code])).toEqual([["D3", "deadline"], ["C5", "deadline"], ["B1", "deadline"], ["B3", "deadline"]]);
  expect(await valuesOf((await changed(hires, [{ cell: "Hires!C3", value: 40 }], { limitMs: Infinity })).file)).toMatchObject({ "Dues!B3": 89 });
});

test("a sheet's name is taken as it is given, and one that Excel does not take is refused with one it does", async () => {
  const r = await changed(hires, [{ renameSheet: "Dues", to: "Dues · hidden" }, { addSheet: "3. May" }]);
  const now = await read(r.file);
  if (!now.ok || now.format !== "workbook") throw new Error("no workbook");
  expect(now.sheets.map((s) => [s.name, s.state])).toEqual([["Hires", "shown"], ["Dues · hidden", "shown"], ["3. May", "shown"]]);
  const no = await refused(hires, [{ addSheet: "" }, { renameSheet: "Dues", to: "a\nb" }, { addSheet: "Fees/May" }, { addSheet: "hires" }]);
  expect(no.refused.map((x) => x.code)).toEqual(Array.from({ length: 4 }, () => "sheet_name_invalid"));
});

test("each change is put to the edit that asked for it, also where rows move and a sheet is renamed in the call", async () => {
  const r = await changed(hires, [{ renameSheet: "Hires", to: "Loans" }, { remove: "Hires!3:3" }, { remove: "Dues" }, { into: "Hires", part: "looks", text: "A4:B4: bold" }]);
  expect(told(r)).toEqual([
    ["removed", "Dues!", "Dues", null, 2],
    ["text", "Loans!", "Hires", "Loans", 0],
    ["removed", "Hires!3:3", "3 | Gig 4 | 2027-04-04 | 30.00 | → 60", null, 1],
    ["text", "Loans!C4", "C5: =SUM(C2:C4) → 69.00", "C4: =SUM(C2:C3) → 39.00", true],
    ["format", "Loans!A3", "A4: plain", "A3: bold", 3],
    ["format", "Loans!B3", "B4: number yyyy\\-mm\\-dd", "B3: number yyyy\\-mm\\-dd · bold", 3],
  ]);
  const both = await refused(hires, [{ remove: "Hires!3:3" }, { cell: "Hires!A3", value: "z" }]);
  expect(both.refused.map((x) => [x.edit, x.code])).toEqual([[1, "cell_removed"]]);
});

test("a rule and the filter of a list take its new rows in, each told once", async () => {
  const after = '<autoFilter ref="A1:B4"/><conditionalFormatting sqref="B2:B4"><cfRule type="cellIs" priority="1" operator="greaterThan"><formula>20</formula></cfRule></conditionalFormatting>';
  const file = book([{ name: "Hires", rows: [["Boat", "Fee"], ["Gig 1", 27], ["Gig 4", 30], ["Punt", 3]], after }]);
  const r = await changed(file, [{ rows: [["Tarn", 1]], into: "Hires" }]);
  expect(r.changes.map((c) => [c.kind, c.part, c.cells])).toEqual([["added", "cells", "5:5"], ["text", "looks", "A1:B5"], ["text", "rules", "B2:B5"]]);
  expect(partsOf(r.file).get("/xl/worksheets/sheet1.xml")).toContain('<autoFilter ref="A1:B5"');
});

test("what is no file, no edit or no name is refused and never thrown", async () => {
  const asks = async (file: unknown, edits: unknown): Promise<unknown> => {
    const r = await change(file as Uint8Array, edits as BookEdit[], BY);
    return r.ok ? "ok" : r.refused.map((x) => x.code);
  };
  const loop: Record<string, unknown> = {};
  loop["cell"] = loop;
  expect(await asks(null, [])).toEqual(["file_unread"]);
  expect(await asks([1, 2], [])).toEqual(["file_unread"]);
  expect(await asks(hires.slice().buffer, [{ cell: "Hires!A9", value: 1 }])).toBe("ok");
  expect(await asks(hires, [null])).toEqual(["edit_unread"]);
  expect(await asks(hires, [loop])).toEqual(["edit_unread"]);
  expect(await asks(hires, [{ cell: "Hires!A9", value: { date: "2027-04-03T00:00:00Z" } }])).toEqual(["date_unread"]);
  expect((await read(hires, { part: 5 } as never)).ok).toBe(false);
});

test("a call puts in thousands of rows, and a formula goes down a whole column as far as the sheet is used", async () => {
  const rows = Array.from({ length: 3000 }, (_, k) => [`Gig ${k}`, null, k]);
  const r = await changed(hires, [{ rows, into: "Hires" }, { cells: "Hires!F:F", formula: "=1" }]);
  const now = await valuesOf(r.file);
  expect(now).toMatchObject({ "Hires!A3004": "Gig 2999", "Hires!C3005": 69 + (2999 * 3000) / 2, "Hires!F3005": 1 });
  expect(now["Hires!F3006"]).toBeUndefined();
});

test("a fault the file has already, as a cell in a style the workbook lacks, holds up no change beside it", async () => {
  const r = await changed(book([{ name: "Loft", rows: [[{ v: 3, s: 99 }, 4]] }]), [{ cell: "Loft!B1", value: 5 }]);
  expect(told(r)).toEqual([["text", "Loft!B1", "B1: 4", "B1: 5", 0]]);
});

test.each<[string, BookEdit, BookEdit]>([
  ["by address", { cell: "Hires!C2", value: 1 }, { cell: "Hires!C2", value: 2 }],
  ["by a row and by address", { line: "Hires!2:2", text: "2 | Gig 1 | 2027-04-09 | 5 | → 54" }, { cell: "Hires!C2", value: 2 }],
  ["among several cells", { cells: "Hires!C2:C3", values: [[1], [2]] }, { cell: "Hires!C2", value: 2 }],
])("a cell written twice in a call, %s, is refused by one code", async (_, first, second) => {
  expect((await refused(hires, [first, second])).refused.map((x) => x.code)).toEqual(["cell_twice"]);
});

test("a formula that nothing changed for keeps its value, one ao cannot work out too, and what reads it goes by that value", async () => {
  const file = book([{ name: "Loft", rows: [[2, { f: 'WEBSERVICE("https://example.com/rate")', v: 5 }, { f: "A1*B1", v: 10 }], [3, { f: "A2*2" }, { f: "B2+A1", v: 8 }]] }]);
  const r = await changed(file, [{ cell: "Loft!A1", value: 4 }]);
  expect(told(r)).toEqual([
    ["text", "Loft!A1", "A1: 2", "A1: 4", 0],
    ["text", "Loft!C1", "C1: =A1*B1 → 10", "C1: =A1*B1 → 20", true],
    ["text", "Loft!C2", "C2: =B2+A1 → 8", "C2: =B2+A1 → 10", true],
  ]);
  // The value that the file had not is no change of anybody's.
  expect(await valuesOf(r.file)).toMatchObject({ "Loft!B2": 6 });
  expect(r.notes.flatMap((n) => (n.code === "worked_out_elsewise" ? [n.said.includes("Loft!B2")] : []))).toEqual([true]);
});

test("a total over groups passes over their own totals, those too that nothing changed for", async () => {
  const total = (of: string, v: number) => ({ f: `SUBTOTAL(9,${of})`, v });
  const file = book([{ name: "Loft", rows: [["Oars", 2], ["Oars", 3], ["Oars in all", total("B1:B2", 5)], ["Masts", 4], ["Masts in all", total("B4:B4", 4)], ["All", total("B1:B5", 9)]] }]);
  const values = await valuesOf((await changed(file, [{ cell: "Loft!B4", value: 6 }])).file);
  expect([values["Loft!B3"], values["Loft!B5"], values["Loft!B6"]]).toEqual([5, 6, 11]);
});

test("a formula with no result in the file gets one as soon as what it reads can be worked out", async () => {
  const file = book([{ name: "Fees", rows: [["Fee", "Third"], [{ f: 'WEBSERVICE("fee")' }, { f: "ROUND(A2/3,2)" }]] }]);
  // A file without any result is compared by what its cells say, so the two lists differ here.
  const r = await wrote(file, [{ cell: "Fees!A2", value: 6 }]);
  expect([told(r).at(-1), r.notes]).toEqual([["text", "Fees!B2", "B2: =ROUND(A2/3,2) →", "B2: =ROUND(A2/3,2) → 2", true], []]);
});

test("a formula that uses a name for its own row of a table follows what changes in that row", async () => {
  const rows = Array.from({ length: 8 }, (_, k): Given[] => [`Gig ${k}`, k + 1, { f: "Own*2", v: (k + 1) * 2 }]);
  const file = book([{ name: "Fees", rows: [["Boat", "Fee", "Twice"], ...rows], table: { name: "Berths", ref: "A1:B9", columns: ["Boat", "Fee"] } }], '<definedName name="Own">Berths[[#This Row],[Fee]]</definedName>');
  const values = await valuesOf((await changed(file, [{ cell: "Fees!B6", value: 100 }])).file);
  expect([values["Fees!C5"], values["Fees!C6"]]).toEqual([8, 200]);
});

test("a range that ends in OFFSET follows the cells between its ends too", async () => {
  const fees = [2, 3, 4, 5, 6];
  const file = book([{ name: "Fees", rows: fees.map((fee, k): Given[] => [fee, null, { f: `SUM(A${k + 1}:OFFSET(A${k + 1},2,0))`, v: fees.slice(k, k + 3).reduce((a, b) => a + b, 0) }]) }]);
  const values = await valuesOf((await changed(file, [{ cell: "Fees!A2", value: 11 }])).file);
  expect(["C1", "C2", "C3"].map((c) => values[`Fees!${c}`])).toEqual([17, 20, 15]);
});

test("a SUMIF whose range to add up is written shorter than the one it looks at follows every cell it adds up", async () => {
  const rows = Array.from({ length: 6 }, (_, k): Given[] => [k % 2 === 0 ? "gig" : "punt", k + 1]);
  const file = book([{ name: "Fees", rows: [...rows, ["Gigs", { f: 'SUMIF(A1:A6,"gig",B1)', v: 9 }], ["Punts", { f: 'AVERAGEIF(A:A,"punt",B1:B2)', v: 4 }]] }]);
  const r = await changed(file, [{ cell: "Fees!B5", value: 50 }, { cell: "Fees!D1", formula: '=SUMIF(A1:A6,"punt",B1)' }]);
  expect(told(r)).toEqual([
    ["added", "Fees!D1", null, 'D1: =SUMIF(A1:A6,"punt",B1) → 12', 1],
    ["text", "Fees!B5", "B5: 5", "B5: 50", 0],
    ["text", "Fees!B7", 'B7: =SUMIF(A1:A6,"gig",B1) → 9', 'B7: =SUMIF(A1:A6,"gig",B1) → 54', true],
  ]);
  expect((await valuesOf((await changed(r.file, [{ cell: "Fees!B6", value: 60 }])).file))["Fees!B8"]).toBe(22);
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

test("a list beside the pivot table that counts it takes rows under its last one, and a row through the pivot is refused with what works", async () => {
  const pivot = { name: "Fees", at: "E1:F6", sheet: "Hires", counts: "A1:C3", fields: ["Boat", "Day", "Fee"] };
  const rows = [["Boat", "Day", "Fee", null, "Boat", "Fee"], ["Gig 1", 1, 27, null, "Gig 1", 27], ["Gig 4", 2, 30, null, "Gig 4", 30], [null, null, null, null, "Punt", 12], [null, null, null, null, "Skiff", 3], [null, null, null, null, "All", 72]];
  const file = book([{ name: "Hires", rows, pivot }]);
  const found = await read(file);
  if (!found.ok || found.format !== "workbook") throw new Error();
  expect(found.lists.map((l) => l.cells)).toEqual(["A1:C3"]);
  const r = await changed(file, [{ rows: [{ Boat: "Gig 7", Day: 3, Fee: 9 }], into: "Hires" }]);
  expect(r.changes.map((c) => c.now)).toEqual(["A4: Gig 7", "B4: 3", "C4: 9", "pivot table on Hires!E1:F6 counts Hires!A1:C4"]);
  expect(partsOf(r.file).get("/xl/pivotCache/pivotCacheDefinition1.xml")).toContain('ref="A1:C4"');
  const no = await refused(file, [{ after: "Hires!3:3", text: "+ | Gig 7 | 3 | 9" }]);
  expect(no.refused[0]).toMatchObject({ edit: 0, code: "kept_part_refers" });
  expect(no.refused[0]?.said).toContain("Hires!E1:F6");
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
});

test("a formula follows every cell it reads: between the ends of a range that names or columns give, and past the one cell a sum names", async () => {
  const names = '<definedName name="First">Loft!$A$1</definedName><definedName name="Last">Loft!$A$4</definedName>';
  const four = (f: string): SheetGiven => ({ name: "Loft", rows: [[1, { f, v: 10 }], [2], [3], [4]] });
  for (const f of ["SUM(First:Last)", "SUM(A1:Last)", "SUM((A1):(A4))", "SUM(A1:INDEX(A1:A4,4))"])
    expect((await valuesOf((await changed(book([four(f)], names), [{ cell: "Loft!A2", value: 20 }])).file))["Loft!B1"]).toBe(28);
  const sumif = book([{ name: "Loft", rows: [["a", 1, { f: 'SUMIF(A1:A3,"b",B1)', v: 5 }], ["b", 2], ["b", 3]] }]);
  expect((await valuesOf((await changed(sumif, [{ cell: "Loft!B3", value: 30 }])).file))["Loft!C1"]).toBe(32);
  const rows = [["Boat", "Fee", "So far"], ...[1, 2, 3].map((fee, k) => [`Gig ${k}`, fee, { f: "SUM(Fees[[#Headers],[Fee]]:Fees[[#This Row],[Fee]])", v: [1, 3, 6][k] ?? 0 }])];
  const table = book([{ name: "Loft", rows, table: { name: "Fees", ref: "A1:C4", columns: ["Boat", "Fee", "So far"] } }]);
  const values = await valuesOf((await changed(table, [{ cell: "Loft!B2", value: 10 }])).file);
  expect([values["Loft!C2"], values["Loft!C3"], values["Loft!C4"]]).toEqual([10, 12, 15]);
});

test("every formula that says the day says the one of the call after a change, as Excel has it", async () => {
  const file = book([{ name: "Loft", rows: [[1, { f: "TODAY()", v: 46000 }, { f: "B1-A1", v: 45999 }, { f: "TODAY()+1", v: 46001 }]] }]);
  const r = await changed(file, [{ cell: "Loft!A1", value: 2 }], { timeZone: "UTC" });
  expect(r.changes.map((c) => [c.cells, c.holds[0]?.value, c.followed ?? false])).toEqual([["A1", 2, false], ["C1", 46446, true]]);
  expect(await valuesOf(r.file)).toMatchObject({ "Loft!B1": 46448, "Loft!C1": 46446, "Loft!D1": 46449 });
  // What only the day changed is told by a note, as compare tells it.
  expect(r.notes.map((n) => [n.code, /^2 formulas .* the first in Loft!B1/u.test(n.said)])).toEqual([["worked_out_elsewise", true]]);
  const told = await compare(file, r.file);
  expect(told.ok && [told.changes.map((c) => c.id), told.notes.map((n) => n.code)]).toEqual([r.changes.map((c) => c.id), ["worked_out_elsewise"]]);
});

test("a formula with a comma outside every bracket is refused, as Excel refuses it", async () => {
  const [no] = (await refused(hires, [{ cell: "Dues!B2", formula: "=B1*2,5" }])).refused;
  expect(no).toMatchObject({ edit: 0, code: "formula_invalid" });
  expect(no?.said).toContain("2.5");
});

test("every formula has its value in the file given back, also where a script had left none", async () => {
  const file = book([{ name: "Loft", rows: [[1, { f: "A1*2" }], [2, { f: "A2*2" }], [3, { f: "SUM(B1:B2)" }], [4, { f: "FORECAST.ETS(4,A1:A3,A1:A3)" }]] }]);
  const all = { "Loft!B1": 2, "Loft!B2": 4, "Loft!B3": 6, "Loft!B4": null };
  const r = await changed(file, [{ cell: "Loft!C1", value: "x" }]);
  expect(await valuesOf(r.file)).toMatchObject(all);
  expect(r.changes.map((c) => [c.cells, c.edit, c.followed ?? false])).toEqual([["C1", 0, false]]);
  expect(r.notes.map((n) => n.code)).toEqual(["worked_out_elsewise", "values_missing"]);
  expect(r.notes[0]?.said).toContain("3 formulas have another value, the first in Loft!B1");
  expect(r.notes[1]?.said).toContain("Loft!B4");
  const none = await changed(file, [], {}, { author: "Ann Teal" });
  expect([await valuesOf(none.file), none.changes, none.notes.map((n) => n.code)]).toMatchObject([all, [], ["worked_out_elsewise", "values_missing"]]);
  expect((await changed(none.file, [], {}, { author: "Ann Teal" })).file).toEqual(none.file);
});

test("with no edit a workbook is worked out for the day and the country given, and nothing else of it changes", async () => {
  const file = book([{ name: "Loft", rows: [[1.5, { f: "TODAY()", v: 46000 }, { f: 'TEXT(A1,"0.0")', v: "1.5" }, { f: "B1+1", v: 46001 }, { f: '"it is "&A1', v: "it is 1.5" }, { f: "Lost*2", v: 8 }]] }]);
  const r = await changed(file, [], { country: "DE", timeZone: "UTC" });
  expect(await valuesOf(r.file)).toMatchObject({ "Loft!B1": 46448, "Loft!C1": "02", "Loft!D1": 46449, "Loft!E1": "it is 1,5", "Loft!F1": 8 });
  expect(r.changes).toEqual([]);
  expect(r.notes.map((n) => [n.code, n.said.includes("Loft!F1")])).toEqual([["values_kept", true], ["worked_out_elsewise", false]]);
  expect(r.notes[1]?.said).toContain("4 formulas have another value, the first in Loft!B1");
  expect((await changed(r.file, [], { country: "DE", timeZone: "UTC" })).file).toEqual(r.file);
});

test("a formula reads a name that stands for a formula or a number, and keeps its value where nothing it reads changed", async () => {
  const names = '<definedName name="All">SUM(Fees!$A$1:$A$3)</definedName><definedName name="Rate">1.5</definedName><definedName name="Half">All/2</definedName><definedName name="Left">Fees!A1</definedName>';
  const file = book([{ name: "Fees", rows: [[10, { f: "All", v: 60 }, { f: "A1*Rate", v: 15 }], [20, { f: "Half+1", v: 31 }], [30, { f: "Rate*2", v: 3 }], [7, { f: "Left", v: 7 }]] }], names);
  const r = await changed(file, [{ cell: "Fees!A2", value: 40 }]);
  expect(r.changes.map((c) => [c.cells, c.holds[0]?.value, c.empty])).toEqual([["B1", 80, undefined], ["A2", 40, undefined], ["B2", 41, undefined]]);
  expect(await valuesOf(r.file)).toMatchObject({ "Fees!C1": 15, "Fees!B3": 3, "Fees!B4": 7 });
  expect(await valuesOf((await changed(file, [{ cell: "Fees!A1", value: 20 }])).file)).toMatchObject({ "Fees!B1": 70, "Fees!C1": 30, "Fees!B2": 36 });
  // One value to a formula that is typed, though it reads several cells.
  expect((await changed(file, [{ cell: "Fees!D1", formula: "=All" }, { cell: "Fees!D2", formula: "=Half*2+All" }])).changes.map((c) => c.now)).toEqual(["D:D: 60 | 120"]);
});

test("a formula over cells whose address it makes is worked out, and keeps its value where the change is elsewhere", async () => {
  const fees = (f: string, v: number): Uint8Array => book([{ name: "Fees", rows: [[1, 10, { f, v }], [2, 20], [3, 30], ["x", 5]] }]);
  const sum = fees('SUM(INDIRECT("B1:B"&A3))', 60);
  expect((await changed(sum, [{ cell: "Fees!A4", value: "y" }])).changes.map((c) => c.cells)).toEqual(["A4"]);
  expect((await valuesOf((await changed(sum, [{ cell: "Fees!B2", value: 21 }])).file))["Fees!C1"]).toBe(61);
  // Its value is the other program's, which ao does not come to: it stays, as nothing the formula reads changed.
  const elsewhere = await changed(fees('INDIRECT("[quay.xlsx]Fees!A1")', 9), [{ cell: "Fees!A4", value: "y" }]);
  expect([elsewhere.changes.length, (await valuesOf(elsewhere.file))["Fees!C1"]]).toEqual([1, 9]);
});

test("a sum over the same cell of several sheets is worked out", async () => {
  const month = (name: string, fee: number): SheetGiven => ({ name, rows: [["Fee", fee]] });
  const file = book([month("Jan", 1), month("It's Feb", 2), month("Mar", 3), { name: "Year", rows: [[{ f: "SUM(Jan:Mar!B1)", v: 6 }, { f: "ROUND(AVERAGE('Jan:Mar'!B1),1)", v: 2 }]] }]);
  const r = await changed(file, [{ cell: "'It''s Feb'!B1", value: 20 }]);
  expect(await valuesOf(r.file)).toMatchObject({ "Year!A1": 24, "Year!B1": 8 });
});

test("a new row has the height that was set by hand for the row above it", async () => {
  const tall = book([{ ...HIRES, height: 30 }]);
  const rows = [["Skiff", { date: "2027-04-05" }, 8]];
  for (const edit of [{ after: "Hires!3:3", rows }, { into: "Hires", rows }] satisfies BookEdit[]) {
    const sheet = partsOf((await changed(tall, [edit])).file).get("/xl/worksheets/sheet1.xml") ?? "";
    expect(sheet.match(/<row [^>]*ht="30"[^>]*>/g)).toHaveLength(6);
  }
});

test("a row right under the headings joins the colour rule over the list, which goes on colouring each row by its own cells", async () => {
  const rule = (f: string): string => `<conditionalFormatting sqref="A2:B4"><cfRule type="expression" priority="1"><formula>${f}</formula></cfRule></conditionalFormatting>`;
  const ruled = async (f: string): Promise<string | undefined> => {
    const file = book([{ name: "Fees", rows: [["Boat", "Fee"], ["Gig", 120], ["Punt", 340], ["Skiff", 95], [], [null, null, null, 300]], after: rule(f) }]);
    const sheet = partsOf((await changed(file, [{ after: "Fees!1:1", rows: [["Dory", 100]] }])).file).get("/xl/worksheets/sheet1.xml");
    return /<conditionalFormatting sqref="A2:B5">.*?<formula>(.*?)<\/formula>/.exec(sheet ?? "")?.[1];
  };
  expect([await ruled("$B2&gt;$D$6"), await ruled("$B2=$B1"), await ruled("SUM($B$2:$B$4)&gt;$B2")]).toEqual(["$B2&gt;$D$7", "$B2=$B1", "SUM($B$2:$B$5)&gt;$B2"]);
});

test("a row put under the shorter of two lists that stand side by side is counted by the total under it", async () => {
  const file = book([{ name: "Fees", rows: [["Boat", "Fee", null, "Who", "Days"], ["Gig", 40, null, "Ann", 8], ["Punt", 15, null, "Ben", 6], ["Skiff", 300, null, "Cleo", 7], [null, null, null, "Dan", 5], [null, null, null, "Eve", 4], [], ["All", { f: "SUM(B2:B4)", v: 355 }, null, "All", { f: "SUM(E2:E6)", v: 30 }]] }]);
  const r = await changed(file, [{ into: "Fees!A1:B4", rows: [["Dory", 10]] }]);
  expect(r.changes.map((c) => c.now)).toEqual(["A5: Dory", "B5: 10", "B8: =SUM(B2:B5) → 365"]);
});

test("the filter, its name and the print area grow with a list, whichever way a row is put under its last one", async () => {
  const names = '<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Fees!$A$1:$B$4</definedName><definedName name="_xlnm.Print_Area" localSheetId="0">Fees!$A$1:$B$4</definedName>';
  const file = book([{ name: "Fees", rows: [["Boat", "Fee"], ["Gig", 40], ["Punt", 15], ["Skiff", 7]], after: '<autoFilter ref="A1:B4"/>' }], names);
  const beside = book([{ name: "Fees", rows: [["Boat", "Fee", null, "Who", "Days"], ["Gig", 40, null, "Ann", 8], ["Punt", 15, null, "Ben", 6], ["Skiff", 7, null, "Cleo", 7], [null, null, null, "Dan", 7]], after: '<autoFilter ref="A1:B4"/>' }], names);
  const rows = [["Dory", 10]];
  const asks: [Uint8Array, BookEdit][] = [[file, { into: "Fees", rows }], [file, { after: "Fees!4:4", rows }], [file, { into: "Fees", text: "+ | Dory | 10" }], [beside, { into: "Fees!A1:B4", rows }]];
  for (const [given, edit] of asks) {
    const r = await changed(given, [edit]);
    const parts = partsOf(r.file);
    expect(parts.get("/xl/worksheets/sheet1.xml")).toContain('<autoFilter ref="A1:B5"');
    expect(parts.get("/xl/workbook.xml")?.match(/Fees!\$A\$1:\$B\$\d/g)).toEqual(["Fees!$A$1:$B$5", "Fees!$A$1:$B$5"]);
    expect(r.changes.filter((c) => /A1:B5|Print_Area/u.test(c.now ?? "")).map((c) => c.part).toSorted()).toEqual(["looks", "sheets"]);
  }
});

test("a row goes in where a formula names a sheet that is not there, and where a name means the sheet that uses it", async () => {
  const names = '<definedName name="Mine">!$B$1</definedName>';
  const file = book([{ name: "Fees", rows: [["Rate", 3], [], ["Boat", "Fee", "Old", "All"], ["Gig", 2, { f: "B4+Lost!A9", v: 5 }, { f: "B4*Mine", v: 6 }], ["Punt", 4, { f: "B5+Lost!A9", v: 7 }, { f: "B5*Mine", v: 12 }]] }], names);
  const r = await changed(file, [{ after: "Fees!4:4", rows: [["Skiff", 5]] }]);
  expect(r.changes.map((c) => c.now)).toEqual(["5 | Skiff | 5 | → #REF! | → 15"]);
  expect(await valuesOf(r.file)).toMatchObject({ "Fees!C4": 5, "Fees!C6": 7, "Fees!D6": 12 });
  expect(await valuesOf((await changed(file, [{ cell: "Fees!B1", value: 10 }])).file)).toMatchObject({ "Fees!D4": 20, "Fees!D5": 40 });
});

test("a formula that makes the address of what it reads follows a move only where it reads another cell then", async () => {
  const f = (text: string, v: number): Given => ({ f: text, v });
  const fees: SheetGiven = { name: "Fees", rows: [["No", "Fee", f('INDIRECT("B5")', 40)], ["a", 10, f('INDIRECT("B"&ROW())', 10)], ["b", 20, f('INDIRECT("B"&ROW()-1)', 10)], ["c", 30, f("OFFSET(C4,0,-1)", 30)], ["d", 40, f('INDIRECT("Dues!A1")', 7)], ["e", 50, f('ROW()+INDIRECT("B2")', 16)]] };
  const file = book([fees, { name: "Dues", rows: [[7, f('INDIRECT("Fees!B2")', 10)]] }]);
  const values = async (edit: BookEdit): Promise<unknown[]> => (await changed(file, [edit])).changes.filter((c) => c.followed === true).map((c) => [`${c.sheet}!${c.cells}`, c.holds[0]?.value, c.empty]);
  expect(await values({ into: "Fees", text: "insert 1 row after 3" })).toEqual([["Fees!C1", 30, undefined], ["Fees!C7", 17, undefined]]);
  expect(await values({ remove: "Fees!4:4" })).toEqual([["Fees!C1", 50, undefined], ["Fees!C5", 15, undefined]]);
  expect(await values({ renameSheet: "Dues", to: "Rent" })).toEqual([["Fees!C5", { error: "#REF!" }, undefined]]);
  const waits = book([{ name: "Fees", rows: [[f('IFERROR(INDIRECT("New!A1"),0)', 0)]] }]);
  expect(await valuesOf((await changed(waits, [{ addSheet: "New" }, { cell: "New!A1", value: 5 }])).file)).toMatchObject({ "Fees!A1": 5 });
});

test("a chart whose title a cell gives moves with that cell's row and sheet", async () => {
  const file = withChart(book([{ name: "Fees", rows: [["Boat", "Fee"], ["Gig", 40], ["Punt", 15], ["Skiff", 7], [], ["Fees of 2027"]] }]), "Fees!$A$6");
  const r = await changed(file, [{ after: "Fees!4:4", rows: [["Dory", 9]] }, { renameSheet: "Fees", to: "Rent" }]);
  expect(partsOf(r.file).get("/xl/charts/chart1.xml")?.match(/<c:f>[^<]*/gu)).toEqual(["<c:f>Rent!$A$7", "<c:f>Rent!$A$2:$A$5", "<c:f>Rent!$B$2:$B$5"]);
});

test("a sheet of 130,000 rows is read", async () => {
  const r = await read(book([{ name: "Fees", rows: Array.from({ length: 130_000 }, (_, k) => [k]) }]));
  expect(r.ok && r.format === "workbook" ? r.cells.length : r).toBe(130_000);
}, 60_000);

test("a formula ao can neither read nor work out keeps its value where the change may not reach it, and the answer says so", async () => {
  const file = book([{ name: "Fees", rows: [[1, { f: "Unknown*2", v: 8 }, { f: "B1+A1", v: 9 }], [2]] }]);
  const far = await changed(file, [{ cell: "Fees!A2", value: 5 }]);
  expect([far.changes.map((c) => c.cells), await valuesOf(far.file)]).toMatchObject([["A2"], { "Fees!B1": 8, "Fees!C1": 9 }]);
  expect(far.notes.map((n) => n.code)).toEqual(["value_unsure"]);
  expect(far.notes[0]?.said).toContain("Fees!B1");
  // One that reads what changed and that value is worked out from the value the file has.
  expect(await valuesOf((await changed(file, [{ cell: "Fees!A1", value: 5 }])).file)).toMatchObject({ "Fees!B1": 8, "Fees!C1": 13 });
});

test("a row among rows that have no formula yet takes none from the rows after them", async () => {
  const file = book([{ name: "Fees", rows: [["Boat", "Year", "Fee", "More than before"], ["Gig", 2026, 100], ["Punt", 2026, 300], ["Gig", 2027, 130, { f: "C4-C2", v: 30 }], ["Punt", 2027, 370, { f: "C5-C3", v: 70 }]] }]);
  const r = await changed(file, [{ after: "Fees!2:2", rows: [["Skiff", 2026, 200]] }]);
  expect(await valuesOf(r.file)).toMatchObject({ "Fees!A3": "Skiff", "Fees!C3": 200, "Fees!D5": 30, "Fees!D6": 70 });
  expect((await valuesOf(r.file))["Fees!D3"]).toBeUndefined();
});

const TOWNS: SheetGiven = { name: "Fees", rows: [["Boat", "Town", "Fee"], ["Gig", "Weston", 120], ["Punt", "Easton", 340], ["Skiff", "Weston", 215], ["Dory", "Norwell", 95]] };
const kept = (r: BookChanged): unknown[] => r.changes.map((c) => [c.cells, c.was, c.now]);

test("a formula that fills several cells is written, and its answer takes as many as it needs from then on", async () => {
  const made = await changed(book([TOWNS]), [{ cell: "Fees!E1", formula: "=UNIQUE(B2:B5)" }, { cell: "Fees!F1", formula: '=FILTER(A2:A5,C2:C5>200,"none")' }, { cell: "Fees!H3", formula: '=F3&"!"' }]);
  expect(kept(made)).toEqual([["E1", null, "E1: =UNIQUE(B2:B5) → Weston"], ["F1", null, 'F1: =FILTER(A2:A5,C2:C5>200,"none") → Punt'], ["E2", null, "E2: → Easton"], ["F2", null, "F2: → Skiff"], ["E3", null, "E3: → Norwell"], ["H3", null, 'H3: =F3&"!" → !']]);
  expect(made.changes.map((c) => c.edit ?? "follows")).toEqual([0, 1, "follows", "follows", "follows", 2]);
  const grown = await changed(made.file, [{ cell: "Fees!C5", value: 400 }]);
  expect(kept(grown)).toEqual([["F3", null, "F3: → Dory"], ["H3", 'H3: =F3&"!" → !', 'H3: =F3&"!" → Dory!'], ["C5", "C5: 95", "C5: 400"]]);
  const less = await changed(grown.file, [{ cells: "Fees!C3:C5", values: [[1], [2], [3]] }]);
  expect(await valuesOf(less.file)).toMatchObject({ "Fees!F1": "none", "Fees!H3": "!" });
  expect((await valuesOf(less.file))["Fees!F2"]).toBeUndefined();
});

test("a formula that fills several cells is laid out anew where a row goes through it, its first cell is written over, or a value stands in its way", async () => {
  const file = (await changed(book([TOWNS]), [{ cell: "Fees!E1", formula: "=SORT(C2:C5)" }])).file;
  const values = async (edit: BookEdit): Promise<unknown[]> => {
    const v = await valuesOf((await changed(file, [edit])).file);
    return ["E1", "E2", "E3", "E4", "E5"].map((at) => v[`Fees!${at}`]);
  };
  expect(await values({ after: "Fees!2:2", rows: [["Yawl", "Easton", 5]] })).toEqual([5, 95, 120, 215, 340]);
  expect(await values({ remove: "Fees!3:3" })).toEqual([95, 120, 215, undefined, undefined]);
  expect(await values({ cell: "Fees!E1", value: 1 })).toEqual([1, undefined, undefined, undefined, undefined]);
  expect(await values({ remove: "Fees!E1" })).toEqual([undefined, undefined, undefined, undefined, undefined]);
  expect(await values({ cell: "Fees!E3", value: 7 })).toEqual([{ error: "#SPILL!" }, undefined, 7, undefined, undefined]);
});

test("a formula entered over its own cells is written over or taken out whole, and never in part", async () => {
  const file = book([{ name: "Fees", rows: [[1, { f: "A1:A3*2", fills: "B1:B3", v: 2 }], [2, { v: 4 }], [3, { v: 6 }]] }]);
  expect(kept(await changed(file, [{ remove: "Fees!B1:B3" }]))).toEqual([["B1", "B1: =A1:A3*2 → 2", null], ["B2", "B2: → 4", null], ["B3", "B3: → 6", null]]);
  expect(await valuesOf((await changed(file, [{ cells: "Fees!B1:B3", formula: "=A1*3" }])).file)).toMatchObject({ "Fees!B1": 3, "Fees!B2": 6, "Fees!B3": 9 });
  const [no] = (await refused(file, [{ cell: "Fees!B2", value: 5 }])).refused;
  expect([no?.code, no?.said]).toEqual(["read_only_cell", "Fees!B2 is a part of the array formula over Fees!B1:B3, which is written or emptied whole: name all of its cells in one edit."]);
});

const LINKED = withLink(book([{ name: "Fees", rows: [[10, { f: "A1*[1]Rates!$B$2", v: 15 }, { f: "SUM([1]Rates!B2:B9)*A1", v: 35 }, { f: "A1*[1]!Dues", v: 20 }, { f: "A1*Rate", v: 15 }]] }], '<definedName name="Rate">[1]Rates!$B$2</definedName>'), { file: "Rates.xlsx", sheets: { Rates: { B2: 1.5, B3: 2 } }, names: { Dues: "Rates!$B$3" } });
const RATES = book([{ name: "Rates", rows: [["Kind", "Rate"], ["Gig", 3], ["Punt", 4], ["Skiff", { f: "B2*2", v: 6 }]] }], '<definedName name="Dues">Rates!$B$3</definedName>');

test("a formula into another workbook is worked out from what the file remembers of it", async () => {
  const r = await changed(LINKED, [{ cell: "Fees!A1", value: 20 }, { cell: "Fees!A2", formula: "=[Rates.xlsx]Rates!B3*2" }]);
  expect(await valuesOf(r.file)).toMatchObject({ "Fees!B1": 30, "Fees!C1": 70, "Fees!D1": 40, "Fees!E1": 30, "Fees!A2": 4 });
  expect(r.changes.find((c) => c.cells === "A2")?.now).toBe("A2: =[1]Rates!B3*2 → 4");
  const not = async (formula: string): Promise<string[]> => (await refused(LINKED, [{ cell: "Fees!A2", formula }])).refused.map((x) => x.code);
  expect([await not("=[Rates.xlsx]Rates!D9"), await not("=[Dues.xlsx]Rates!B2")]).toEqual([["link_unknown"], ["link_unknown"]]);
});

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

test("a function of one value over several gives one for each, in as many cells", async () => {
  const file = book([{ name: "Fees", rows: [[3, 1, 100], [1, 2, 200], [2, 3, 300]] }]);
  const values = async (formula: string): Promise<unknown[]> => (await changed(file, [{ cell: "Fees!H1", formula }])).changes.map((c) => [c.cells, c.holds[0]?.value, c.empty?.code].filter((x) => x !== undefined));
  expect(await values("=MOD(B1:B3,2)")).toEqual([["H1", 1], ["H2", 0], ["H3", 1]]);
  expect(await values("=VLOOKUP(A1:A3,B1:C3,2,FALSE)")).toEqual([["H1", 300], ["H2", 100], ["H3", 200]]);
  expect(await values('=INDIRECT("B1:B"&A3)')).toEqual([["H1", 1], ["H2", 2]]);
  expect(await values("=INDEX(B1:C3,2,0)")).toEqual([["H1", 2], ["I1", 200]]);
  expect(await values("={1,2}")).toEqual([["H1", 1], ["I1", 2]]);
  expect(await values("=SORT(A1:A3,,-1)")).toEqual([["H1", 3], ["H2", 2], ["H3", 1]]);
  // One of a single cell is a plain formula.
  const one = await changed(file, [{ cell: "Fees!H1", formula: '=INDIRECT("B"&A3)' }]);
  expect(partsOf(one.file).get("/xl/worksheets/sheet1.xml")).toContain('<c r="H1"><f>INDIRECT("B"&amp;A3)</f><v>2</v></c>');
});

test("a formula of several cells grows in a sum of its own, reads another one of the same call, and comes back once nothing is in its way", async () => {
  const file = book([{ name: "Fees", rows: [[2]] }]);
  const made = await changed(file, [{ cell: "Fees!B1", formula: "=SEQUENCE(A1)*10" }, { cell: "Fees!C1", formula: "=B1#+1" }]);
  const grown = await changed(made.file, [{ cell: "Fees!A1", value: 3 }]);
  expect(await valuesOf(grown.file)).toMatchObject({ "Fees!B3": 30, "Fees!C1": 11, "Fees!C3": 31 });
  const stopped = await changed(grown.file, [{ cell: "Fees!B2", value: "x" }]);
  expect(await valuesOf(stopped.file)).toMatchObject({ "Fees!B1": { error: "#SPILL!" }, "Fees!B2": "x" });
  expect(await valuesOf((await changed(stopped.file, [{ remove: "Fees!B2" }])).file)).toMatchObject({ "Fees!B2": 20, "Fees!C2": 21 });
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

test("a name for a cell of the row that uses it stays so where rows go in and out", async () => {
  const file = book([{ name: "Fees", rows: [[0, 4, { f: "Fee*2", v: 8 }], [0, 2, { f: "Fee*2", v: 4 }], [0, 7, { f: "Fee*2", v: 14 }]] }], '<definedName name="Fee">Fees!$B1</definedName>');
  const r = await changed(file, [{ into: "Fees", text: "insert 1 row before 1" }]);
  expect(partsOf(r.file).get("/xl/workbook.xml")).toContain(">Fees!$B1</definedName>");
  expect((await valuesOf((await changed(r.file, [{ cell: "Fees!B3", value: 5 }])).file))["Fees!C3"]).toBe(10);
  expect((await changed(file, [{ remove: "Fees!1:1" }])).changes).toHaveLength(1);
});

test("rows go above a sum that no word names as one, and into a table beside which something stands", async () => {
  const sum = await changed(book([{ name: "Fees", rows: [["Boat", "Fee"], ["Gig", 4], ["Punt", 7], [null, { f: "SUM(B2:B3)", v: 11 }]] }]), [{ into: "Fees", rows: [["Skiff", 5]] }]);
  expect(await valuesOf(sum.file)).toMatchObject({ "Fees!A4": "Skiff", "Fees!B5": 16 });
  const twice = (v: number): Given => ({ f: "Boats[[#This Row],[Fee]]*2", v });
  const table = book([{ name: "Fees", rows: [["Boat", "Fee", "Twice"], ["Gig", 4, twice(8)], ["Punt", 7, twice(14)], [null, null, null, null, "note"]], table: { name: "Boats", ref: "A1:C3", columns: ["Boat", "Fee", "Twice"] } }]);
  const r = await changed(table, [{ into: "Boats", rows: [["Yawl", 1]] }]);
  expect(await valuesOf(r.file)).toMatchObject({ "Fees!A4": "Yawl", "Fees!C4": 2, "Fees!E4": "note" });
});

test("what reads a cell that an answer leaves is worked out anew, and an answer in a table has no room", async () => {
  const file = (await changed(book([{ name: "Fees", rows: [[3], [1], [2]] }]), [{ cell: "Fees!D1", formula: "=SORT(A1:A3)" }, { cell: "Fees!F1", formula: "=SUM(D2:D3)" }])).file;
  expect(await valuesOf((await changed(file, [{ remove: "Fees!D1" }])).file)).toMatchObject({ "Fees!F1": 0 });
  expect(await valuesOf((await changed(file, [{ cell: "Fees!D3", value: "x" }])).file)).toMatchObject({ "Fees!D1": { error: "#SPILL!" }, "Fees!F1": 0 });
  const table = book([{ name: "Fees", rows: [["Fee"], [1], [2]], table: { name: "Boats", ref: "A1:A3", columns: ["Fee"] } }]);
  expect(await valuesOf((await changed(table, [{ cell: "Fees!A3", formula: "=SEQUENCE(2)" }])).file)).toMatchObject({ "Fees!A3": { error: "#SPILL!" } });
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

test("cells that move take along what reads them and what lies on them", async () => {
  const rules =
    '<conditionalFormatting sqref="F2:F4"><cfRule type="expression" priority="1"><formula>$B2&gt;2</formula></cfRule></conditionalFormatting>' +
    '<conditionalFormatting sqref="B2:B6"><cfRule type="expression" priority="2"><formula>B2&gt;A2</formula></cfRule></conditionalFormatting>' +
    '<dataValidations count="2"><dataValidation type="list" sqref="G2:G4"><formula1>$B$2:$B$4</formula1></dataValidation><dataValidation type="whole" sqref="B2:B4"><formula1>0</formula1><formula2>9</formula2></dataValidation></dataValidations>';
  const file = book(
    [
      { name: "Dues", rows: [["Boat", "Fee", null, { f: "SUM(Lot)", v: 6 }], ["Gig", { v: 1, s: MONEY }, null, { f: "B2*2", v: 2 }], ["Punt", { v: 2, s: BOLD }, null, { f: "B3*2", v: 4 }], ["Dory", 3, null, { f: "SUM(B2:B3)", v: 3 }]], after: rules },
      { name: "Quay", rows: [["x", { f: "Dues!B2", v: 1 }]] },
    ],
    '<definedName name="Lot">Dues!$B$2:$B$4</definedName>',
  );
  const r = await changed(file, [{ move: "Dues!B2:B4", to: "Dues!E3" }]);
  const [sheet, main] = ["/xl/worksheets/sheet1.xml", "/xl/workbook.xml"].map((p) => partsOf(r.file).get(p) ?? "");
  expect(main).toContain(">Dues!$E$3:$E$5</definedName>");
  expect(sheet?.match(/sqref="[^"]*"|<formula1?>.*?<\/formula1?>/gu)).toEqual(['sqref="F2:F4"', "<formula>$E3&gt;2</formula>", 'sqref="B5:B6"', "<formula>B5&gt;A5</formula>", 'sqref="E3:E5"', "<formula>E3&gt;A2</formula>", 'sqref="G2:G4"', "<formula1>$E$3:$E$5</formula1>", 'sqref="E3:E5"', "<formula1>0</formula1>"]);
  expect(r.changes.filter((c) => c.part === "cells" && c.followed).map((c) => c.now)).toEqual(["D2: =E3*2 → 2", "D3: =E4*2 → 4", "D4: =SUM(E3:E4) → 3", "B1: =Dues!E3 → 1"]);
  // A formula that goes to another sheet reads on what it read, and a rule stays on its own.
  const away = await changed(shop, [{ move: "Dues!C2:D2", to: "Quay!C5" }]);
  expect(away.changes.map((c) => c.now).filter((x) => x?.includes("="))).toEqual(["C6: =SUM(C2:C4) → 39", "D6: =SUM(D2:D4)*Rate → 7.8", "A3: =Quay!C5 → 27", "D5: =C5*2 → 54"]);
  expect(await valuesOf(away.file)).toMatchObject({ "Quay!C5": 27, "Quay!D5": 54 });
  expect((await refused(file, [{ move: "Dues!B2:B4", to: "Quay!C1" }])).refused[0]?.code).toBe("move_parts");
  // One that would read itself there stays where it is.
  expect((await refused(shop, [{ move: "Quay!A3", to: "Dues!C2" }])).refused[0]?.code).toBe("circular_reference");
});

test("a table, a comment, a chart's cells and a formula that fills several cells move whole", async () => {
  const table = { name: "Boats", ref: "A1:B3", columns: ["Boat", "Fee"] };
  const listed = await changed(book([{ name: "Dues", rows: [["Boat", "Fee", null, { f: "SUM(Boats[Fee])", v: 3 }], ["Gig", 1], ["Punt", 2]], table }]), [{ move: "Dues!A1:B3", to: "Dues!A6" }]);
  expect(partsOf(listed.file).get("/xl/tables/table1.xml")).toContain('ref="A6:B8"');
  expect(await valuesOf(listed.file)).toMatchObject({ "Dues!D1": 3, "Dues!B8": 2 });
  const noted = await changed(shop, [{ cell: "Dues!B2", comment: "Which one?" }]);
  expect((await changed(noted.file, [{ move: "Dues!B2", to: "Dues!F9" }])).changes.filter((c) => c.line.startsWith("note:")).map((c) => c.now)).toEqual([null, "note on F9 by Ann Teal: Which one?"]);
  const sorted = await changed(shop, [{ cell: "Dues!F1", formula: "=SORT(C2:C4)" }]);
  expect(await valuesOf((await changed(sorted.file, [{ move: "Dues!C2:C4", to: "Dues!H2" }])).file)).toMatchObject({ "Dues!F1": 9, "Dues!F3": 30 });
  expect(await valuesOf((await changed(sorted.file, [{ move: "Dues!F1:F3", to: "Dues!H1" }])).file)).toMatchObject({ "Dues!H1": 9, "Dues!H3": 30 });
});

test("a workbook that lacks its styles, as some programs write one, takes a look and a day", async () => {
  const plain = book([{ name: "Dues", rows: [["Boat", "Fee"], ["Gig", 3]] }]);
  const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
  for (const styles of [`<styleSheet ${NS}/>`, `<x:styleSheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:cellXfs count="1"><x:xf/></x:cellXfs></x:styleSheet>`]) {
    const r = await changed(over(plain, { "/xl/styles.xml": styles }), [{ cell: "Dues!B2", value: { date: "2027-02-03" } }, { into: "Dues", part: "looks", text: "A1:B1: bold" }]);
    expect(r.changes.filter((c) => c.edit !== null).map((c) => c.now)).toEqual(["B2: 2027-02-03", "A1:B1: bold", "widths: B 11"]);
  }
});

test("a row among blank ones is known by the looks of those round it, and every edit has its change", async () => {
  const form = book([{ name: "Form", rows: [["Skipper"], [{ v: "", s: BOLD }], [{ v: "", s: MONEY }], [{ v: "", s: DAY }], ["Signed"]] }]);
  const gone = await changed(form, [{ remove: "Form!3:3" }]);
  expect(gone.changes.map((c) => [c.kind, c.line, c.edit])).toEqual([["removed", "Form!3:3", 0]]);
  // Of blank rows that look alike the files do not say which is new, and `moved` does.
  const plain = await wrote(book([{ name: "Form", rows: [["Skipper"], [], [], ["Signed"]] }]), [{ into: "Form", text: "insert 1 row after 2" }]);
  expect([plain.changes.map((c) => [c.kind, c.edit]), plain.moved]).toEqual([[["added", 0]], [{ sheet: "Form", axis: "rows", from: 3, count: 1_048_574 - 1, to: 4 }]]);
});

test("a blank column between others is told as new, and the others are the ones they were", async () => {
  const file = book([{ name: "Dues", rows: [["Boat", "Fee"], ["Gig", 1], ["Punt", 2]] }]);
  for (const [text, cells] of [["insert 1 column before A", "A:A"], ["insert 1 column before B", "B:B"]] as const)
    expect((await changed(file, [{ into: "Dues", text }])).changes.map((c) => [c.kind, c.cells, c.edit])).toEqual([["added", cells, 0]]);
});

test("a hidden last row that goes is not told as shown again, and how the pages are set up is told", async () => {
  const last = over(shop, { "/xl/worksheets/sheet2.xml": (xml) => xml.replace('<row r="2">', '<row r="2" hidden="1">').replace(/<row r="3".*?<\/row>/su, "") });
  expect((await changed(last, [{ remove: "Quay!2:2" }])).changes.map((c) => [c.kind, c.line])).toEqual([["removed", "Quay!2:2"]]);
  const wide = await changed(shop, [{ line: "Dues", text: "1. Dues · A4 · landscape" }]);
  expect(wide.changes.map((c) => [c.kind, c.was, c.now, c.edit])).toEqual([["text", "Dues", "Dues · A4 · landscape", 0]]);
});

test("choices given again stay, given otherwise change their rule, and a table is made shorter", async () => {
  const once = await changed(shop, [{ choices: ["Gig", "Punt"], of: "Dues!B2:B4" }]);
  const said = async (edit: BookEdit): Promise<unknown[]> => (await changed(once.file, [edit])).changes.map((c) => c.now);
  expect(await said({ choices: ["Gig", "Punt"], of: "Dues!B2:B4" })).toEqual([]);
  expect(await said({ choices: ["Gig", "Punt"], of: "Dues!B2:B9" })).toEqual(["validation B2:B9: takes one of: Gig, Punt"]);
  expect(await said({ choices: ["Dory"], of: "Dues!B2:B4" })).toEqual(["validation B2:B4: takes one of: Dory"]);
  expect(await said({ choices: null, of: "Dues!B2:B4" })).toEqual([null]);
  const table = book([{ name: "Dues", rows: [["Boat", "Fee"], ["Gig", 1], ["Punt", 2]], table: { name: "Boats", ref: "A1:B3", columns: ["Boat", "Fee"] } }]);
  expect((await changed(table, [{ table: "Boats", over: "Dues!A1:B2" }])).changes.map((c) => c.now)).toEqual(["table Boats: Dues!A1:B2"]);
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

test("a sheet put in among several that a formula adds up is counted, and a filter goes with its cells", async () => {
  const run = book([{ name: "Jan", rows: [[1, { f: "SUM(Jan:Mar!A1)", v: 13 }]] }, { name: "Mar", rows: [[12]] }, { name: "Dory", rows: [[100]] }]);
  expect(await valuesOf((await changed(run, [{ addSheet: "Feb", copyOf: "Dory", after: "Jan" }])).file)).toMatchObject({ "Jan!B1": 113 });
  const filtered = book([{ name: "Dues", rows: [["Boat", "Fee", "x"], ["Gig", 1]], after: '<autoFilter ref="A1:B2"/>' }], '<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Dues!$A$1:$B$2</definedName>');
  // One cell is all that is left, too little for `compare` to know its column by.
  expect(partsOf((await wrote(filtered, [{ remove: "Dues!A:B" }])).file).get("/xl/workbook.xml")).not.toContain("_FilterDatabase");
});

test("a workbook handed in without its values has them, lacks no sheet that is read, and an empty cell of it is 0", async () => {
  const rates = book([{ name: "Rates", rows: [["Gig", { f: "1+4" }]] }]);
  const file = book([{ name: "Dues", rows: [[10]] }]);
  const books = { "Rates.xlsx": rates };
  const r = await changed(file, [{ cell: "Dues!B1", formula: "=A1*[Rates.xlsx]Rates!B1" }, { cell: "Dues!C1", formula: "=[Rates.xlsx]Rates!Z9+1" }], { books });
  expect(await valuesOf(r.file)).toMatchObject({ "Dues!B1": 50, "Dues!C1": 1 });
  const not = await change(r.file, [], { ...BY, books: { "Rates.xlsx": file } });
  expect(not.ok ? null : not.refused[0]?.code).toBe("books_unfit");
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

test("a chart that finds its names through a name for cells or a table's column shows what these cells say now", async () => {
  const cached = (ref: string): string => `<c:f>${ref}</c:f><c:strCache><c:ptCount val="3"/>${["Gig", "Punt", "Skiff"].map((t, k) => `<c:pt idx="${k}"><c:v>${t}</c:v></c:pt>`).join("")}</c:strCache>`;
  const rows: SheetGiven["rows"] = [["Boat", "Fee"], ["Gig", 40], ["Punt", 15], ["Skiff", 7]];
  const sheets: SheetGiven[] = [{ name: "Fees", rows }, { name: "Yard", rows, table: { name: "Boats", ref: "A1:B4", columns: ["Boat", "Fee"] } }];
  for (const [formula, cell] of [["Fees!$A$2:$A$4", "Fees!A2"], ["Boats[Boat]", "Yard!A2"]] as const) {
    const plain = withChart(book(sheets, `<definedName name="boats_shown">${formula}</definedName>`), "Fees!$A$1");
    const file = over(plain, { "/xl/charts/chart1.xml": (xml) => xml.replace("<c:f>Fees!$A$2:$A$4</c:f>", cached("[0]!boats_shown")) });
    const r = await changed(file, [{ cell, value: "Yawl" }]);
    expect([...(partsOf(r.file).get("/xl/charts/chart1.xml") ?? "").matchAll(/<c:v>([A-Z][a-z]+)</gu)].map((m) => m[1]).filter((t) => t !== "Boat")).toEqual(["Yawl", "Punt", "Skiff"]);
  }
});

test.each<[string, BookEdit[], [string, string | null][]]>([
  ["two cells of a new column", [{ cell: "Hires!D3", value: "Reed" }, { cell: "Hires!D4", value: "Sedge" }], [["added", "D:D"]]],
  ["the cells of a row that the call puts in", [{ rows: [["Tern", 1, "x"]], after: "Hires!4:4" }, { cell: "Hires!A6", value: "Reed" }, { cell: "Hires!C6", value: "Sedge" }], [["added", "5:5"], ["added", "7:7"]]],
  ["two blocks of new rows", [{ cells: "Hires!A5:A6", values: [["Tern"], ["Osier"]] }, { cells: "Hires!C5:C6", values: [["Punt"], ["Dory"]] }], [["added", "5:5"], ["added", "6:6"]]],
])("what several edits wrote in one row or column that is new is one change, and none of them has lost its words: %s", async (_, edits, told) => {
  const file = book([{ name: "Hires", rows: [["Boat", "Days", "Note"], ["Gig 1", 12, "paid"], ["Gig 2", 27, "leaks"], ["Gig 3", 30, "new"]] }]);
  const r = await changed(file, edits);
  expect(r.changes.map((c) => [c.kind, c.cells])).toEqual(told);
});

test("a row in the middle of a long list moves every formula, name, rule and filter under it, and nothing else is told", async () => {
  const [count, after] = [3000, 1500];
  const rows = Array.from({ length: count }, (_, k): Given[] => {
    const r = k + 2;
    return [`Boat ${k % 7}`, k, { f: `B${r}*$H$1`, v: k * 2 }, { f: `SUM(B$2:B${r})`, v: (k * (k + 1)) / 2 }, { f: `Rates!A${r}+Rates!$A$2000`, v: 0 }];
  });
  const file = book(
    [
      { name: "Log", rows: [["Boat", "Hours", "Fee", "So far", "Rate", null, null, 2], ...rows], after: `<autoFilter ref="A1:E${count + 1}"/><conditionalFormatting sqref="B1400:B1600"><cfRule type="cellIs" priority="1" operator="greaterThan"><formula>$B$1590</formula></cfRule></conditionalFormatting>` },
      { name: "Rates", rows: [[0], [{ f: `SUMIFS(Log!B2:B${count + 1},Log!A2:A${count + 1},"Boat 3")`, v: 643_929 }], [{ f: "Log!B1400+Log!$B$1700", v: 3096 }], [{ f: "SUM(Log!B:B)", v: 4_498_500 }]] },
    ],
    `<definedName name="Late">Log!$B$2900</definedName>`,
  );
  const done = await changed(file, [{ rows: [["Boat 3", 10, null, null, null]], after: `Log!${after}:${after}` }]);
  const now = await read(done.file);
  if (!now.ok || now.format !== "workbook") throw new Error("unread");
  const at = new Map(now.cells.map((c) => [`${c.sheet}!${c.cell}`, c]));
  for (const r of [1400, after, after + 1, after + 2, 1700, count + 2]) {
    const above = r <= after;
    expect(at.get(`Log!C${r}`)?.formula).toBe(`=B${r}*$H$1`);
    if (r === after + 1) continue;
    expect(at.get(`Log!B${r}`)?.value).toBe(above ? r - 2 : r - 3);
    expect(at.get(`Log!E${r}`)?.formula).toBe(`=Rates!A${above ? r : r - 1}+Rates!$A$2000`);
    expect(at.get(`Log!D${r}`)).toMatchObject({ formula: `=SUM(B$2:B${r})`, value: above ? ((r - 2) * (r - 1)) / 2 : ((r - 3) * (r - 2)) / 2 + 10 });
  }
  expect(["A2", "A3", "A4"].map((c) => [at.get(`Rates!${c}`)?.formula, at.get(`Rates!${c}`)?.value])).toEqual([
    [`=SUMIFS(Log!B2:B${count + 2},Log!A2:A${count + 2},"Boat 3")`, 643_939],
    ["=Log!B1400+Log!$B$1701", 3096],
    ["=SUM(Log!B:B)", 4_498_510],
  ]);
  const said = now.lines.map((l) => l.text).join("\n");
  expect(said).toContain("Late: Log!$B$2901");
  expect(said).toContain("conditional B1400:B1601: ");
  expect(said).toContain("$B$1591");
  // What follows is told once each: the new row, the totals so far under it, and what reads the list.
  expect(done.changes.filter((c) => c.kind === "added").map((c) => c.line)).toEqual([`Log!${after + 1}:${after + 1}`]);
  const compared = await compare(file, done.file);
  expect(compared.ok && compared.changes.length).toBe(done.changes.length);
});

test("a column goes though another sheet adds up whole columns, beside it and over it", async () => {
  const file = book([
    { name: "Fees", rows: [["Boat", "Hours", "Fee", "Tax"], ["Ada", 2, 10, 1], ["Bea", 3, 20, 2]] },
    { name: "Sum", rows: [[{ f: "SUM(Fees!D:D)", v: 3 }, { f: "SUM(Fees!B:C)", v: 35 }]] },
  ]);
  const r = await changed(file, [{ remove: "Fees!B:B" }]);
  expect(partsOf(r.file).get("/xl/worksheets/sheet2.xml")).toMatch(/<f>SUM\(Fees!C:C\)<\/f><v>3<\/v>.*<f>SUM\(Fees!B:B\)<\/f><v>30<\/v>/u);
});

test("a range written from its lower cell up goes with its rows, and is written from the upper one down", async () => {
  const file = book([
    { name: "Fees", rows: [["Fee", 10], ["Tax", 2], ["Net", 8]] },
    { name: "Sum", rows: [[{ f: "SUM(Fees!B3:B2)", v: 10 }]] },
  ]);
  const r = await changed(file, [{ into: "Fees", text: "insert 1 row after 1" }]);
  expect(partsOf(r.file).get("/xl/worksheets/sheet2.xml")).toContain("<f>SUM(Fees!B3:B4)</f><v>10</v>");
});

test("rows put in by a line move every reference below them, in a column that goes on past the total too", async () => {
  const shares = (n: number): SheetGiven["rows"][number] => [null, null, { f: `B${n}/$B$5`, v: 0 }];
  const file = book([
    { name: "Fees", rows: [["Client", "Net", "Share"], ["Quay", 10, { f: "B2/$B$5", v: 10 / 60 }], ["Weir", 20, { f: "B3/$B$5", v: 20 / 60 }], ["Lock", 30, { f: "B4/$B$5", v: 0.5 }], ["Total", { f: "SUM(B2:B4)", v: 60 }, { f: "B5/$B$5", v: 1 }], shares(6)] },
    { name: "Sum", rows: [["All", { f: "Fees!$B$5", v: 60 }]] },
  ]);
  for (const before of [3, 4, 5]) {
    const r = await changed(file, [{ into: "Fees", text: `insert 1 row before ${before}` }]);
    const read1 = await read(r.file);
    if (!read1.ok || read1.format !== "workbook") throw new Error(JSON.stringify(read1));
    const formulas = read1.cells.flatMap((c) => (c.formula === undefined || c.formula === null ? [] : [[`${c.sheet}!${c.cell}`, c.formula, c.value]]));
    expect(formulas.filter(([at]) => String(at).startsWith("Fees!C")).map(([, f]) => f), `before ${before}`).toEqual([2, 3, 4, 5, 6, 7].map((n) => `=B${n}/$B$6`));
    expect(formulas).toContainEqual(["Fees!C6", "=B6/$B$6", 1]);
    expect(formulas).toContainEqual(["Sum!B1", "=Fees!$B$6", 60]);
  }
});
