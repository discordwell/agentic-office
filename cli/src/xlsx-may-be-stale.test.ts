// Whether a workbook changed outside the tools needs its formulas worked out at all: only where a formula kept its result
// while something it reads, at any depth, is another, or where a formula holds no result.
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { expect, it } from "vitest";
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import { mayBeStale } from "../../engine/service/src/core/calc/may-be-stale.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

interface Kiln {
  readonly pots?: number | string;
  readonly total?: number | null;
  readonly twice?: number;
  readonly note?: string;
  readonly rate?: string;
}

/** Pots of two days, their total in B4, twice that in B5, and in B6 a price by the name Rate; B7 is a note nothing reads. */
function kiln({ pots = 30, total = 50, twice = 100, note = "Fired on Monday", rate = "Kiln!$D$1" }: Kiln): WorkbookModel {
  const s = new XSheet("Kiln");
  s.line(1, 1, [{ v: "Day" }, { v: "Pots" }, null, { v: 4 }]);
  s.line(2, 1, [{ v: "Monday" }, { v: pots }]);
  s.line(3, 1, [{ v: "Tuesday" }, { v: 20 }]);
  s.line(4, 1, [{ v: "Total" }, total === null ? { f: "SUM(B2:B3)" } : { f: "SUM(B2:B3)", v: total }]);
  s.line(5, 1, [{ v: "Twice" }, { f: "B4*2", v: twice }]);
  s.line(6, 1, [{ v: "Price" }, { f: "Rate*10", v: 40 }]);
  s.line(7, 1, [{ v: "Note" }, { v: note }]);
  const read = modelOf(writeXlsx({ title: "Kiln", sheets: [s], names: [{ name: "Rate", formula: rate }], date1904: false }));
  if (typeof read === "string") throw new Error(read);
  return read.model;
}

it.each<[string, Kiln, boolean]>([
  ["a figure changed and its total kept", { pots: 36 }, true],
  ["a figure and its total changed, and what reads the total kept", { pots: 36, total: 56 }, true],
  ["a figure changed and every formula over it worked out again", { pots: 36, total: 56, twice: 112 }, false],
  ["a figure gone to a word", { pots: "none" }, true],
  ["a cell changed that no formula reads", { note: "Fired on Friday" }, false],
  ["a name that leads elsewhere", { rate: "Kiln!$B$3" }, true],
  ["a formula with no result", { total: null }, true],
])("tells of %s whether a result may be stale", (_, change, stale) => {
  expect(mayBeStale(kiln(change), kiln({}))).toBe(stale);
});
