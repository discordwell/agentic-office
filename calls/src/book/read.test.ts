// What a program gets of a workbook it has as bytes: its lines as the folder writes them, and the same cells as data.
import { expect, test } from "vitest";
import { change, read, type BookReading, type ReadOptions } from "../index.ts";
import { book, BOLD, DAY, MONEY } from "../testing/book.ts";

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

test("a table that has headings and no row yet is told with the formula that stands under them", async () => {
  const file = book([{ name: "Dues", rows: [["Boat", "Fee", "Twice"], [null, null, { f: "B2*2", v: 0 }]], table: { name: "Boats", ref: "A1:C1", columns: ["Boat", "Fee", "Twice"] } }]);
  expect((await reading(file)).lists.map((l) => l.headings.map((h) => h.formula))).toEqual([[null, null, "=B2*2"]]);
});

test("no two columns of a list go by one word, also where a heading is another column's letters", async () => {
  const r = await read(book([{ name: "Dues", rows: [["C", "Boat", null], ["a", "b", "c"], ["d", "e", "f"]] }]), { list: "Dues", where: { C: "f" } });
  expect(r.ok && r.format === "workbook" ? r.rows?.map((x) => x.values) : r).toEqual([{ A: "d", Boat: "e", C: "f" }]);
});
