// What change does to a workbook a program holds as bytes: the cells, rows and sheets asked for, everything that
// follows from them, and nothing else.
import { expect, test } from "vitest";
import { change, read, type BookChanged, type BookEdit, type ChangeOptions, type Refused } from "../index.ts";
import { book, BOLD, DAY, MONEY, partsOf, type SheetGiven } from "../testing/book.ts";

const BY: ChangeOptions = { author: "Ann Teal", now: new Date("2027-03-02T09:00:00Z") };
async function changed(file: Uint8Array, edits: readonly BookEdit[], more: Partial<ChangeOptions> = {}): Promise<BookChanged> {
  const r = await change(file, edits, { ...BY, ...more });
  if (!r.ok || r.format !== "workbook") throw new Error(JSON.stringify(r));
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
  expect((await changed(file, [{ remove: "Stock!2:2" }])).moved.slice(0, 2)).toEqual([
    { sheet: "Stock", axis: "rows", from: 2, count: 1, to: null },
    { sheet: "Stock", axis: "rows", from: 3, count: 1_048_574, to: 2 },
  ]);
  const wider = await changed(file, [{ into: "Stock", text: "insert 1 column after A" }]);
  expect(wider.moved).toEqual([{ sheet: "Stock", axis: "columns", from: 2, count: 16_382, to: 3 }]);
  expect(told(wider)).toEqual([["added", "Stock!B:B", null, "B:B:", 0]]);
  expect(wider.notes).toEqual([]);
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
  expect(widths(await changed(file, edits, { onlyAsked: false }))).toEqual([expect.stringMatching(/^widths: B(?:\d| · C|:C|[ ])+$/u)]);
});
