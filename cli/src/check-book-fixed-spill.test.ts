// ao check on a formula that filled as many cells as its list is long and fills a fixed number of them since a save.
import { readFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { editedPart } from "./testing/book-part.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const BOATS = ["Tern", "Heron", "Alder", "Heron", "Tern"];
/** Sheet "Trips", a boat a row, and `formula` in D2 over D2 to D4, `marked` as one that fills what its list takes. */
function trips(formula: string, marked: boolean, title = "Trips"): string {
  const s = new XSheet("Trips");
  s.line(1, 1, [{ v: "Boat" }, { v: "Loads" }, { v: "" }, { v: title }]);
  BOATS.forEach((v, k) => s.line(k + 2, 1, [{ v }, { v: k + 3 }]));
  s.line(2, 4, [{ f: formula, v: "Tern" }]);
  s.line(3, 4, [{ v: "Heron" }]);
  s.line(4, 4, [{ v: "Alder" }]);
  const bytes = new Uint8Array(readFileSync(bookFile("Trips.xlsx", [s])));
  const made = editedPart(bytes, "xl/worksheets/sheet1.xml", (xml) => xml.replace(/<c r="D2"([^>]*)><f>/u, `<c r="D2"$1${marked ? ' cm="1"' : ""}><f t="array" ref="D2:D4">`));
  return written("Trips.xlsx", made);
}
async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ") && /list/u.test(l));
}

it("names a list's formula that a save fixed to the cells it filled", async () => {
  const formula = "_xlfn.UNIQUE(A2:A6)";
  expect(await said(trips(formula, false, "Boats"), trips(formula, true))).toEqual([
    `- sheet "Trips", D2: \`=${formula}\` filled as many cells as its list is long, and fills the cells of today's list alone now, D2:D4: a longer list will be cut off there and a shorter one show #N/A, as the save left out what marks such a formula. Write cm="1" on its <c> in the sheet's XML, and put xl/metadata.xml back from the file as it was, with its lines in [Content_Types].xml and xl/_rels/workbook.xml.rels (openpyxl keeps none of them), or have it entered anew in Excel.`,
  ]);
});

it("says nothing where the mark stayed, where it was none, or where the list is always as long", async () => {
  const formula = "_xlfn.UNIQUE(A2:A6)";
  expect(await said(trips(formula, true, "Boats"), trips(formula, true))).toEqual([]);
  expect(await said(trips(formula, false, "Boats"), trips(formula, false))).toEqual([]);
  expect(await said(trips("_xlfn._xlws.SORT(A2:A4)", false, "Boats"), trips("_xlfn._xlws.SORT(A2:A4)", true))).toEqual([]);
});
