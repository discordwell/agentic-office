// SHAPE of the calls: what `change` says it changed is what `compare` finds between the two files, for each kind of edit.
import { expect, it } from "vitest";
import { change, compare, read, type BookChange, type BookEdit } from "../index.ts";
import { book, BOLD, DAY, type SheetGiven } from "../testing/book.ts";

const HIRES: SheetGiven = {
  name: "Hires",
  rows: [
    ["Boat", "Day", "Hours", "Fee", "Total"],
    ["Gig 1", { v: 46_480, s: DAY }, 3, 24, { f: "C2*D2", v: 72 }],
    ["Gig 2", { v: 46_481, s: DAY }, 2, 27, { f: "C3*D3", v: 54 }],
    ["Gig 3", { v: 46_482, s: DAY }, 4, 30, { f: "C4*D4", v: 120 }],
    ["Gig 4", { v: 46_483, s: DAY }, 3, 21, { f: "C5*D5", v: 63 }],
    [{ v: "All", s: BOLD }, null, null, null, { f: "SUM(E2:E5)", v: 309 }],
  ],
};
const PLAIN = book([HIRES, { name: "Dues", rows: [["Rate", 5], ["Due", { f: "Hires!E6*Rate", v: 1545 }]] }], '<definedName name="Rate">Dues!$B$1</definedName>');

const EDITS: Readonly<Record<string, readonly BookEdit[]>> = {
  "a cell": [{ cell: "Hires!C3", value: 5 }],
  "a cell emptied": [{ remove: "Hires!D4" }],
  "a cell by its line": [{ line: "Hires!4:4", text: "4 | Gig 3 | 2027-04-05 | 4 | 31 | →" }],
  "a formula": [{ cell: "Dues!B2", formula: "=Hires!E6*Rate+1" }],
  "a formula filled along cells": [{ cells: "Hires!F2:F5", formula: "=E2*2" }],
  "a cell on an empty row": [{ cell: "Hires!A9", value: "Paid in cash" }],
  "rows after a row": [{ rows: [["Gig 9", { date: "2027-04-07" }, 1, 20]], after: "Hires!3:3" }],
  "rows of a list": [{ rows: [{ Boat: "Gig 7", Hours: 2, Fee: 28 }, { Boat: "Gig 8", Hours: 1, Fee: 9 }], into: "Hires" }],
  "a row taken out": [{ remove: "Hires!3:3" }],
  "a column taken out": [{ remove: "Hires!B:B" }],
  "a list sorted": [{ into: "Hires", text: "sort rows 2 to 5 by D descending" }],
  "a comment": [{ cell: "Hires!A3", comment: "Leaks a little" }],
  "a look": [{ into: "Hires", part: "looks", text: "A1:E1: bold · fill FFEE99" }],
  "widths": [{ into: "Hires", part: "looks", text: "widths: A 24" }],
  "merged cells": [{ into: "Hires", part: "looks", text: "A8:C8: merged" }],
  "a rule": [{ into: "Hires", part: "rules", text: "conditional D2:D5: red when value > 25" }],
  "a list of choices": [{ into: "Hires", part: "rules", text: "validation C2:C5: takes one of: 1, 2, 3" }],
  "a chart": [{ into: "Hires", part: "charts", text: 'chart: column "Fees" · at G2:M16 · categories A2:A5 · series D2:D5 named D1' }],
  "how a sheet prints": [{ line: "Hires", text: '1. Hires · opens here · prints row 1 atop each page · A4 · landscape · footer "&CPage &P"' }],
  "a hidden column": [{ into: "Hires", part: "looks", text: "C:C: hidden" }],
  "the look of a column with nothing in it": [{ into: "Hires", part: "looks", text: "H:H: italic" }],
  "a blank column put in": [{ into: "Hires", text: "insert 1 column after B" }],
  "a sheet put in": [{ addSheet: "Notes" }],
  "a sheet copied": [{ addSheet: "Hires May", copyOf: "Hires", after: "Hires" }],
  "a row and a cell taken out of a sheet renamed": [{ remove: "Hires!3:3" }, { remove: "Hires!D4" }, { renameSheet: "Hires", to: "Boat hires" }],
  "a sheet renamed": [{ renameSheet: "Hires", to: "Boat hires" }],
  "a sheet taken out": [{ cell: "Dues!B2", value: 0 }, { remove: "Hires" }],
};

const plain = (changes: readonly BookChange[]): unknown[] => changes.map(({ edit: _, followed: __, empty, ...c }) => ({ ...c, isEmpty: empty !== undefined }));

/** Taken away again, on a sheet that is renamed by the same save. */
const DRESS: readonly BookEdit[] = [
  { cell: "Hires!A3", comment: "Leaks a little" },
  { into: "Hires", part: "rules", text: "conditional D2:D5: red when value > 25" },
  { into: "Hires", part: "looks", text: "A8:C8: merged" },
  { into: "Hires", part: "charts", text: 'chart: column "Fees" · at G2:M16 · categories A2:A5 · series D2:D5 named D1' },
];
const RENAMED: BookEdit = { renameSheet: "Hires", to: "Boat hires" };
const UNDRESS: Readonly<Record<string, readonly BookEdit[]>> = {
  "a comment taken away": [{ remove: "note:Hires!A3" }, RENAMED],
  "a rule taken away": [{ remove: "rules:Hires!D2:D5" }, RENAMED],
  "a rule with another limit": [{ line: "rules:Hires!D2:D5", text: "conditional D2:D5: red when value > 26" }],
  "a chart in another place": [{ line: "charts:Hires!1", text: 'chart 1: column "Fees" · at H4:N18 · categories A2:A5 · series D2:D5 named D1' }],
  "cells parted": [{ into: "Hires", part: "looks", text: "A8:C8: not merged" }, RENAMED],
};
const BY = { author: "Ann Teal", now: new Date("2027-03-02T09:00:00Z") };

it.each([...Object.entries(EDITS), ...Object.entries(UNDRESS)])("change and compare tell the same of %s", async (name, edits) => {
  const file = name in UNDRESS ? await saved(PLAIN, DRESS) : PLAIN;
  const r = await change(file, edits, BY);
  if (!r.ok || r.format !== "workbook") throw new Error(JSON.stringify(r));
  const seen = await compare(file, r.file);
  if (!seen.ok || seen.format !== "workbook") throw new Error(JSON.stringify(seen));
  expect(r.changes.length).toBeGreaterThan(0);
  // Only formulas and the width a value needs follow an edit; everything else is what one asked for.
  expect(r.changes.filter((c) => c.edit === undefined && !/^looks:.*widths$/u.test(c.line) && ![...c.held, ...c.holds].some((x) => x.formula !== null)).map((c) => c.line)).toEqual([]);
  expect(plain(seen.changes)).toEqual(plain(r.changes));
  expect(seen.moved).toEqual(r.moved);
  // The line that a change names is one that `read` shows.
  const lines = new Set(await linesOf(r.file));
  const unread = r.changes.filter((c) => c.kind !== "removed" && c.kind !== "moved" && !/^(?:\d+:\d+|[A-Z]+:[A-Z]+)$/u.test(c.cells ?? "") && !/^looks:/u.test(c.line) && !lines.has(c.line));
  expect(unread.map((c) => c.line)).toEqual([]);
});

it("credits each change of a call to the edit that asked for it", async () => {
  const edits: readonly BookEdit[] = [
    { into: "Hires", part: "looks", text: "A2:B2: bold" },
    { into: "Hires", part: "looks", text: "widths: A 24" },
    { into: "Hires", part: "looks", text: "heights: 1 30" },
    { into: "Hires", part: "looks", text: "A8:C8: merged" },
    { into: "Hires", part: "looks", text: "A10:C10: merged" },
    { into: "Hires", part: "rules", text: "conditional D2:D5: red when value > 25" },
    { into: "Hires", part: "rules", text: "conditional C2:C5: green fill when value > 2" },
    { cell: "Hires!A3", comment: "Leaks a little" },
    { into: "Hires", part: "looks", text: "C:C: hidden" },
    { cell: "Hires!C3", value: 9 },
    { remove: "Old" },
  ];
  const r = await change(book([HIRES, { name: "Old", rows: [["Sold", 2]] }]), edits, BY);
  if (!r.ok || r.format !== "workbook") throw new Error(JSON.stringify(r));
  expect(Object.fromEntries(r.changes.flatMap((c) => (c.edit === undefined ? [] : [[c.line, c.edit]])))).toEqual({
    Old: 10, "Hires!3:3": 9, "note:Hires!A3": 7, "looks:Hires!A2": 0, "looks:Hires!B2": 0, "looks:Hires!widths": 1, "looks:Hires!heights": 2, "looks:Hires!C:C": 8, "looks:Hires!A8:C8": 3, "looks:Hires!A10:C10": 4, "rules:Hires!D2:D5": 5, "rules:Hires!C2:C5": 6,
  });
  expect(r.notes).toEqual([]);
});

const saved = async (file: Uint8Array, edits: readonly BookEdit[]): Promise<Uint8Array> => {
  const r = await change(file, edits, BY);
  if (!r.ok) throw new Error(JSON.stringify(r));
  return r.file;
};
async function linesOf(file: Uint8Array): Promise<string[]> {
  const r = await read(file);
  return r.ok ? r.lines.map((l) => l.line) : [];
}
