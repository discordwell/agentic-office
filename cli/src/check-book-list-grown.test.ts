// ao check on a drop-down list whose choices stand in cells, where a change put one more right under them.
import { afterEach, expect, it } from "vitest";
import { XSheet, type XBook } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

interface Made {
  readonly choices?: readonly string[];
  /** The last row of the choices that the list reads. */
  readonly last?: number;
  /** The mooring of the third boat. */
  readonly third?: string;
  readonly under?: string;
  readonly named?: boolean;
  readonly second?: boolean;
  /** What each choice's row sums, and the row under them. */
  readonly sums?: readonly [of: (row: number) => string, under: string];
}

/** Sheet "Boats": a boat a row from row 2, its mooring chosen from sheet "Moorings". */
function book({ choices = ["Quay", "Pontoon"], last = 3, third = "Quay", under, named = false, second = false, sums }: Made = {}): string {
  const boats = new XSheet("Boats");
  boats.cols.push({ min: 1, max: 2, width: 16 });
  boats.line(1, 1, [{ v: "Boat" }, { v: "Mooring" }]);
  ["Tern", "Skua", "Plover", "Dunlin"].forEach((v, k) => boats.line(k + 2, 1, [{ v }, { v: k === 2 ? third : "Pontoon" }]));
  const moorings = new XSheet("Moorings");
  moorings.cols.push({ min: 1, max: 1, width: 30 });
  moorings.line(1, 1, [{ v: "Name" }]);
  choices.forEach((v, k) => moorings.line(k + 2, 1, [{ v }, ...(sums === undefined ? [] : [{ f: sums[0](k + 2), v: k + 1 }])]));
  if (under !== undefined) moorings.line(choices.length + 2, 1, [{ v: under }, ...(sums === undefined ? [] : [{ f: sums[1], v: 0 }])]);
  const range = `Moorings!$A$2:$A$${last}`;
  boats.validations.push({ sqref: "B2:B5", type: "list", formula1: named ? "Berths" : range });
  if (second) moorings.validations.push({ sqref: "C2:C9", type: "list", formula1: range });
  const names: XBook["names"] = named ? [{ name: "Berths", formula: range }] : [];
  return bookFile("Boats.xlsx", [boats, moorings], names);
}

async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
const GROWN = ["Quay", "Pontoon", "Buoy"];

it("names a choice put under those that a drop-down list reads, once, also where a cell of the list holds it", async () => {
  const line =
    '- sheet "Boats", B2 to B5: its drop-down list does not offer "Buoy", put in under its choices at Moorings!A4: it reads Moorings!A2:A3. Have it read =Moorings!$A$2:$A$4 (openpyxl: formula1 of the DataValidation).';
  expect(await said(book({ choices: GROWN }), book())).toEqual([line]);
  expect(await said(book({ choices: GROWN, third: "Buoy" }), book())).toEqual([line]);
  expect(await said(book({ choices: GROWN, last: 4, third: "Buoy" }), book())).toEqual([]);
});

it("names all the lists that read those cells in one line, and the name that stands for them", async () => {
  expect(await said(book({ choices: GROWN, second: true }), book({ second: true }))).toEqual([
    '- sheet "Boats", B2 to B5 and Moorings!C2 to C9: their drop-down lists do not offer "Buoy", put in under their choices at Moorings!A4: they read Moorings!A2:A3. Have them read =Moorings!$A$2:$A$4 (openpyxl: formula1 of the DataValidation).',
  ]);
  expect(await said(book({ choices: GROWN, named: true }), book({ named: true }))).toEqual([
    '- sheet "Boats", B2 to B5: its drop-down list does not offer "Buoy", put in under its choices at Moorings!A4: it reads Berths, Moorings!A2:A3. Have the name "Berths" stand for Moorings!$A$2:$A$4.',
  ]);
});

it("says nothing of a note under the choices, nor of what stood under them before", async () => {
  expect(await said(book({ under: "Ask the yard before you add one." }), book())).toEqual([]);
  expect(await said(book({ choices: GROWN }), book({ choices: GROWN, third: "Pontoon" }))).toEqual([]);
  expect(await said(book({ under: "Ask the yard before you add one" }), book())).toEqual([]);
});

it("says nothing of a row that sums the boats with no mooring, and names a choice whose row sums its own", async () => {
  const of = (row: number): string => `COUNTIF(Boats!B2:B5,A${row})`;
  const old = book({ sums: [of, ""] });
  expect(await said(book({ under: "No mooring given", sums: [of, 'COUNTIF(Boats!B2:B5,"")'] }), old)).toEqual([]);
  expect(await said(book({ under: "No fixed mooring", sums: [of, of(4)] }), old)).toEqual([expect.stringContaining('its drop-down list does not offer "No fixed mooring"')]);
});
