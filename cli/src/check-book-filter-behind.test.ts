// ao check on a filter that no longer fits its rows: a script that sorts a filtered list leaves the hidden rows on their
// numbers, and one that writes a filter with openpyxl hides none.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { editedPart } from "./testing/book-part.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

async function said(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("filter"));
}

type Row = readonly [boat: string, state: string, days: number];
const BOATS: readonly Row[] = [["Heron", "Late", 3], ["Tern", "Back", 0], ["Dunlin", "Late", 9], ["Plover", "Out", 0], ["Curlew", "Back", 0], ["Knot", "Late", 1]];
const LATE = '<filterColumn colId="1"><filters><filter val="Late"/></filters></filterColumn>';

/** The boats a row each from row 2, with the rows `hidden` out of view and a filter set to `set`. */
function boats(rows: readonly Row[], hidden: readonly number[], set = LATE, state = "State"): string {
  const s = new XSheet("Boats");
  s.line(1, 1, ["Boat", state, "Days"].map((v) => ({ v })));
  rows.forEach((row, k) => s.line(k + 2, 1, row.map((v) => ({ v }))));
  const file = bookFile("Boats.xlsx", [s]);
  const edit = (xml: string): string =>
    xml.replace(/<row r="(\d+)"/gu, (row, r: string) => (hidden.includes(Number(r)) ? `${row} hidden="1"` : row)).replace("</sheetData>", `</sheetData><autoFilter ref="A1:C${rows.length + 1}">${set}</autoFilter>`);
  writeFileSync(file, editedPart(new Uint8Array(readFileSync(file)), "xl/worksheets/sheet1.xml", edit));
  return file;
}
const FILTERED = [3, 5, 6];
const sorted = BOATS.toSorted(([a], [b]) => a.localeCompare(b));

it("names the rows that a filter is set to show and hides since the list was sorted", async () => {
  // Curlew, Dunlin, Heron, Knot, Plover, Tern.
  expect(await said(boats(sorted, FILTERED), boats(BOATS, FILTERED))).toEqual([
    '- sheet "Boats", rows 3 and 5: they hold what the filter is set to show, State "Late", and are hidden, and rows 2 and 7, which do not, are shown: the hidden rows stayed on their numbers, and Excel looks at the filter again only when somebody applies it. Show the rows that fit the filter and hide the others (openpyxl: sheet.row_dimensions[row].hidden).',
  ]);
  expect(await said(boats(sorted, [2, 6, 7]), boats(BOATS, FILTERED))).toEqual([]);
});

it("does not name a new row that a person has not filtered yet, nor rows that were hidden by hand before", async () => {
  expect(await said(boats([...BOATS, ["Ruff", "Out", 0]], FILTERED), boats(BOATS, FILTERED))).toEqual([]);
  expect(await said(boats(BOATS, [2, ...FILTERED]), boats(BOATS, [2, ...FILTERED]))).toEqual([]);
});

it("takes a filter for the one it was where its column has another heading, and does not name a total that it leaves in view", async () => {
  // The last boat came in after the filter was applied.
  const more: readonly Row[] = [...BOATS, ["Ruff", "Out", 0]];
  expect(await said(boats(more, FILTERED, LATE, "Where it is"), boats(more, FILTERED))).toEqual([]);
  const totalled: readonly Row[] = [...BOATS, ["Total", "", 13]];
  expect(await said(boats(totalled, FILTERED), boats(totalled, [], ""))).toEqual([]);
  expect(await said(boats(totalled, [3, 5]), boats(totalled, [], ""))).toEqual([expect.stringContaining('sheet "Boats", row 6: the filter is set to show State "Late", which it does not hold')]);
});

it("names a filter that a script set and that hides nothing", async () => {
  const line = '- sheet "Boats", rows 3, 5 and 6: the filter is set to show State "Late", which they do not hold, and are shown all the same: Excel hides rows only when somebody applies the filter. Hide them (openpyxl: sheet.row_dimensions[row].hidden = True), or leave the filter\'s buttons without what it is set to.';
  expect(await said(boats(BOATS, []), boats(BOATS, [], ""))).toEqual([line]);
  expect(await said(boats(BOATS, []))).toEqual([line]);
  expect(await said(boats(BOATS, FILTERED), boats(BOATS, [], ""))).toEqual([]);
  expect(await said(boats(BOATS, [], ""))).toEqual([]);
  // What a rule or a colour picks is not read.
  expect(await said(boats(BOATS, [], '<filterColumn colId="2"><customFilters><customFilter operator="greaterThan" val="2"/></customFilters></filterColumn>'))).toEqual([]);
});
