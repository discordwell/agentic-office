// What a program gets of a workbook it has as bytes: its lines as the folder writes them, and the same cells as data.
import { expect, test } from "vitest";
import { change, read, type BookReading, type ReadOptions } from "../index.ts";
import { book, BOLD, DAY, MONEY, OPEN, type Given } from "../testing/book.ts";

async function reading(file: Uint8Array, options: ReadOptions = {}): Promise<BookReading> {
  const r = await read(file, options);
  if (!r.ok || r.format !== "workbook") throw new Error(JSON.stringify(r));
  return r;
}

const HIRES = {
  name: "Hires",
  rows: [
    [{ v: "Boat", s: BOLD }, { v: "Day", s: BOLD }, { v: "Fee", s: BOLD }, { v: "Twice", s: BOLD }],
    ["Gig 1", { v: 46480, s: DAY }, { v: 27, s: MONEY }, { f: "C2*2", v: 54 }],
    ["0042", { v: 46481.604166666664, s: DAY }, { v: 30.5, s: MONEY }, { f: "C3*2", v: 61 }],
    ["Punt", { v: 46482, s: DAY }, { v: 12, s: MONEY }, { f: "C4*2", v: 24 }],
    [null],
    ["All", null, { f: "SUM(C2:C4)", v: 69.5, s: MONEY }, true],
  ],
};

test("a sheet's lines are named by their addresses, and its cells stand beside them as data", async () => {
  const r = await reading(book([HIRES]));
  const lines = r.lines.filter((l) => l.part === "cells").map(({ line, cells, text }) => [line, cells, text]);
  expect(lines).toEqual([
    ["list:Hires!A1:D6", "A1:D6", "## A1:D6: a row a line, its cells in columns A to D · header row 1"],
    ["Hires!1:1", "A1:D1", "1 | Boat | Day | Fee | Twice"],
    ["Hires!D2:D4", "D2:D4", "D2:D4: =C2*2"],
    ["Hires!2:2", "A2:D2", "2 | Gig 1 | 2027-04-03 | 27.00 | → 54"],
    ["Hires!3:3", "A3:D3", "3 | 0042 | 2027-04-04 14:30 | 30.50 | → 61"],
    ["Hires!4:4", "A4:D4", "4 | Punt | 2027-04-05 | 12.00 | → 24"],
    ["Hires!6:6", "A6:D6", "6 | All |  | =SUM(C2:C4) → 69.50 | TRUE"],
  ]);
  const held = Object.fromEntries(r.cells.map((c) => [c.cell, [c.value, c.shown, c.formula]]));
  expect(held).toMatchObject({
    B2: [{ date: "2027-04-03" }, "2027-04-03", null],
    A3: ["0042", "0042", null],
    B3: [{ date: "2027-04-04T14:30" }, "2027-04-04", null],
    C3: [30.5, "30.50", null],
    C6: [69.5, "69.50", "=SUM(C2:C4)"],
    D6: [true, "TRUE", null],
  });
  expect(r.lists).toEqual([
    {
      sheet: "Hires",
      cells: "A1:D4",
      table: null,
      header: 1,
      total: 6,
      headings: [
        { column: "A", text: "Boat", formula: null },
        { column: "B", text: "Day", formula: null },
        { column: "C", text: "Fee", formula: null },
        { column: "D", text: "Twice", formula: "=C2*2" },
      ],
    },
  ]);
  expect(r.lines.filter((l) => l.part === "looks").map((l) => l.line)).toContain("looks:Hires!A1:D1");
});

test("part takes a sheet or some of its cells, find words of any line, and the sheets and lists are told all the same", async () => {
  const file = book([HIRES, { name: "Night shift", rows: [["Lamp", 3]] }]);
  const cells = async (options: ReadOptions): Promise<string[]> => (await reading(file, options)).cells.map((c) => `${c.sheet} ${c.cell}`);
  expect(await cells({ part: "Night shift" })).toEqual(["Night shift A1", "Night shift B1"]);
  expect(await cells({ part: "'Night shift'!B1:C9" })).toEqual(["Night shift B1"]);
  const some = await reading(file, { part: "Hires!A3:B3", find: "0042" });
  expect(some.lines.map((l) => l.line)).toEqual(["Hires!3:3"]);
  expect(some.sheets.map((s) => s.name)).toEqual(["Hires", "Night shift"]);
  expect(some.lists).toHaveLength(1);
  expect(await read(file, { part: "Tarn!A1" })).toEqual({
    ok: false,
    refused: [{ edit: null, code: "sheet_unknown", said: "No sheet is named Tarn. The workbook's sheets are Hires, Night shift." }],
  });
});

test("a sheet says whether it is hidden, frozen and protected, and which cells its owner left open", async () => {
  const file = book([
    { name: "Berths", rows: [["Berth", "Metres"], ["B1", { v: 8, s: OPEN }], ["B2", { v: 9, s: OPEN }]], before: '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" state="frozen"/></sheetView></sheetViews>', after: '<sheetProtection sheet="1" password="CAFE"/>' },
    { name: "Old", rows: [], state: "hidden" },
  ]);
  const { sheets, facts } = await reading(file);
  expect(sheets.map(({ said: _, ...s }) => s)).toEqual([
    { name: "Berths", state: "shown", cells: "A1:B3", frozen: "A2", protected: { password: true, free: ["B2:B3"] } },
    { name: "Old", state: "hidden", cells: null, frozen: null, protected: null },
  ]);
  expect(facts).toMatchObject({ macros: false, signed: false, locked: false, links: [], pivots: [] });
  expect(facts.refuses.map((r) => [r.code, r.cells])).toEqual([["protected_sheet", "Berths"]]);
});

test("a sheet of more rows than a call takes arguments is read and changed", async () => {
  const file = book([{ name: "Log", rows: Array.from({ length: 130_000 }, (_, k) => [k]) }]);
  const r = await reading(file, { part: "Log!A129999:A130000" });
  expect(r.lines.map((l) => l.text)).toEqual(["A129999: 129998", "A130000: 129999"]);
  const c = await change(file, [{ cell: "Log!A70000", value: 5 }], { author: "Mara" });
  expect(c.ok && c.changes.map((x) => [x.line, x.now])).toEqual([["Log!A70000", "A70000: 5"]]);
});

test("rows go into and out of a sheet that has more of them, each with a height, than a call takes arguments", async () => {
  const last = 130_000;
  const file = book([{ name: "Log", height: 16, rows: Array.from({ length: last }, (_, k) => (k === 0 ? [k, { f: `SUM(A1:A${last})`, v: ((last - 1) * last) / 2 }] : [k])) }]);
  const c = await change(file, [{ remove: "Log!20:20" }, { into: "Log", text: "insert 1 row after 70000" }, { cell: "Log!C70000", value: 0.5 }], { author: "Mara" });
  if (!c.ok || c.format !== "workbook") throw new Error(JSON.stringify(c));
  expect(c.changes.map((x) => [x.kind, x.line, x.now])).toEqual([
    ["text", "Log!B1", `B1: =SUM(A1:A${last}) → ${((last - 1) * last) / 2 - 19}`],
    ["removed", "Log!20:20", null],
    ["added", "Log!C69999", "C69999: 0.5"],
    ["added", "Log!70000:70000", "70000 |"],
  ]);
  const r = await reading(c.file, { part: `Log!A69999:C${last}` });
  expect([r.cells[0], r.cells[1], r.cells[2], r.cells.at(-1)].map((x) => [x?.cell, x?.value])).toEqual([["A69999", 69_999], ["C69999", 0.5], ["A70001", 70_000], [`A${last}`, last - 1]]);
});

test("a part of a large sheet reads as it does among all of it, with what its rules and formulas say of other cells", async () => {
  const kinds = '<dataValidations count="1"><dataValidation type="list" sqref="B2:B3001"><formula1>Kinds!$A$1:$A$2</formula1></dataValidation></dataValidations>';
  const rows = Array.from({ length: 3000 }, (_, k): Given[] => [`Boat ${k}`, k % 2 === 0 ? "gig" : "yawl", k, k / 8, k + 0.5, k * 3, { v: k, s: MONEY }, { f: `C${k + 2}*2`, v: k * 2 }]);
  const file = book([
    { name: "Boats", rows: [["Boat", "Kind", "a", "b", "c", "d", "e", "Twice"], ...rows, [], ["Counted by Ida Moss"], [null, { f: "SUM(C2:C3001)", v: 4_498_500 }, { f: "SUM(D2:D3001)", v: 562_312.5 }]], after: kinds },
    { name: "Kinds", rows: [["gig"], ["yawl"]] },
  ]);
  const all = await reading(file);
  for (const part of ["Boats!A1500:B1502", "Boats!H2:H4", "Boats!C3004", "Boats!3003:3009", "Boats!B:B", "Kinds!A2"]) {
    const some = await reading(file, { part });
    const names = some.lines.map((l) => l.line);
    expect(names.length).toBeGreaterThan(0);
    expect(some.lines).toEqual(all.lines.filter((l) => names.includes(l.line)));
    expect([some.sheets, some.lists, some.facts]).toEqual([all.sheets, all.lists, all.facts]);
  }
  const some = await reading(file, { part: "Boats!B1500:B1501" });
  expect(some.lines.map((l) => l.line)).toEqual(["list:Boats!A1:H3001", "Boats!1500:1500", "Boats!1501:1501", "rules:Boats!B2:B3001"]);
  expect(some.lines.at(-1)?.text).toContain("gig, yawl");
});

test("the cells of a part are those of its rows, though the line that heads their list is given with them", async () => {
  const rows = Array.from({ length: 30 }, (_, k): Given[] => [`Boat ${k}`, k, { f: `B${k + 2}*2`, v: k * 2 }]);
  const file = book([{ name: "Boats", rows: [["Boat", "Hours", "Twice"], ...rows] }]);
  const r = await reading(file, { part: "Boats!A9:B10" });
  expect(r.lines.map((l) => l.line)).toEqual(["list:Boats!A1:C31", "Boats!9:9", "Boats!10:10"]);
  expect(r.cells.map((c) => c.cell)).toEqual(["A9", "B9", "C9", "A10", "B10", "C10"]);
  const down = await reading(file, { part: "Boats!C:C" });
  expect(down.cells.length).toBe((await reading(file)).cells.length);
});

test("a table that has headings and no row yet is told with the formula that stands under them", async () => {
  const file = book([{ name: "Dues", rows: [["Boat", "Fee", "Twice"], [null, null, { f: "B2*2", v: 0 }]], table: { name: "Boats", ref: "A1:C1", columns: ["Boat", "Fee", "Twice"] } }]);
  expect((await reading(file)).lists.map((l) => l.headings.map((h) => h.formula))).toEqual([[null, null, "=B2*2"]]);
});

test("one list is read as data by its headings, some of its rows, with no line or cell beside", async () => {
  const file = book([{ name: "Dues", rows: [["No.", "Boat", "Due", "Fee", "Fee"], ["A-1", "Gig", { v: 46480, s: DAY }, 27, { f: "D2*2", v: 54 }], ["A-2", "Punt", null, 30, { f: "D3*2", v: 60 }], ["A-3", "gig ", null, 9, { f: "D4*2", v: 18 }], ["All", null, null, { f: "SUM(D2:D4)", v: 66 }]] }]);
  const rows = async (options: ReadOptions): Promise<unknown> => {
    const r = await read(file, { list: "Dues", ...options });
    return r.ok && r.format === "workbook" ? [r.lines.length + r.cells.length, r.lists[0]?.cells, r.found, r.rows] : r;
  };
  const first = { line: "Dues!2:2", row: 2, values: { "No.": "A-1", Boat: "Gig", Due: { date: "2027-04-03" }, D: 27, E: 54 } };
  expect(await rows({ where: { "No.": "a-1" } })).toEqual([0, "A1:E4", 1, [first]]);
  expect(await rows({ where: { Boat: ["Gig"] }, from: 1, count: 1 })).toMatchObject([0, "A1:E4", 2, [{ line: "Dues!4:4" }]]);
  expect(await rows({ where: { Due: { date: "2027-04-03" }, D: 27 } })).toMatchObject([0, "A1:E4", 1, [first]]);
  expect(await rows({ where: { Due: null } })).toMatchObject([0, "A1:E4", 2, [{ row: 3 }, { row: 4 }]]);
  expect(await rows({ where: { Due: { date: "3 April" } } })).toMatchObject({ ok: false, refused: [{ code: "date_unread" }] });
  expect(await rows({ where: { Price: 1 } })).toMatchObject({ ok: false, refused: [{ code: "heading_unknown" }] });
  expect(await read(file, { list: "Quay" })).toMatchObject({ ok: false, refused: [{ code: "address_unread" }] });
});

test("the facts alone come with the sheets and no line, list or cell", async () => {
  expect(await read(book([{ name: "Dues", rows: [["No."], [1]] }]), { only: "facts" })).toMatchObject({ ok: true, lines: [], lists: [], cells: [], sheets: [{ name: "Dues", cells: "A1:A2" }], facts: { macros: false } });
});

test("no two columns of a list go by one word, also where a heading is another column's letters", async () => {
  const r = await read(book([{ name: "Dues", rows: [["C", "Boat", null], ["a", "b", "c"], ["d", "e", "f"]] }]), { list: "Dues", where: { C: "f" } });
  expect(r.ok && r.format === "workbook" ? r.rows?.map((x) => x.values) : r).toEqual([{ A: "d", Boat: "e", C: "f" }]);
});
