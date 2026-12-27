// ao check on the links of a workbook that lead to a place in it that a click does not reach: a sheet that is not there,
// one whose name needs quotation marks and has none, and an address that Excel takes for the name of a file.
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { withPart } from "./testing/book-part.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { readFileSync, writeFileSync } from "node:fs";

afterEach(removeCopies);

/** A workbook whose sheet "Jobs" has these formulas in A3 and below, beside a sheet of the name `other`. */
function jobs(formulas: readonly string[], other = "Refit 2031", places: readonly string[] = []): string {
  const [s, t] = [new XSheet("Jobs"), new XSheet(other)];
  s.put(1, 1, { v: "Where to look" });
  s.put(2, 1, { v: other });
  formulas.forEach((f, k) => s.put(k + 3, 1, { f, v: "Open" }));
  t.line(1, 1, [{ v: "Boat" }, { v: "Days" }]);
  for (const [k, boat] of ["Skiff", "Gig", "Barge", "Punt"].entries()) t.line(k + 2, 1, [{ v: boat }, { v: 4 + k }]);
  const file = bookFile("Refit.xlsx", [s, t]);
  if (places.length === 0) return file;
  const links = places.map((p, k) => `<hyperlink ref="A${k + 3}" location="${p}" display="Open"/>`).join("");
  writeFileSync(file, withPart(new Uint8Array(readFileSync(file)), "xl/worksheets/sheet1.xml", "</sheetData>", `</sheetData><hyperlinks>${links}</hyperlinks>`));
  return file;
}
async function links(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => /^- .*\blinks? /u.test(l));
}

it("names a link whose sheet stands without the quotation marks that its name needs, typed or put together", async () => {
  const says = 'the sheet "Refit 2031" without the quotation marks that such a name needs: Excel answers a click with "Reference isn\'t valid". Write "#\'Refit 2031\'!';
  expect(await links(jobs(['HYPERLINK("#Refit 2031!B2","Open")']), jobs([]))).toEqual([`- sheet "Jobs", A3: its link names ${says}B2".`]);
  expect(await links(jobs(['HYPERLINK("#"&A2&"!A1","Open")', 'HYPERLINK("#"&A2&"!A2","Open")']))).toEqual([`- sheet "Jobs", A3 to A4: their links name ${says}A1", and the others so.`]);
  expect(await links(jobs([], "Refit 2031", ["Refit 2031!A1"]))).toEqual([`- sheet "Jobs", A3: its link names ${says}A1".`]);
});

it("names a link to a sheet that is not there, by its new name where a change gave it one, and one that Excel takes for a file", async () => {
  expect(await links(jobs(['HYPERLINK("#Bills!A1","Open")']))).toEqual(['- sheet "Jobs", A3: its link leads to the sheet "Bills", which this workbook does not have: a click finds nothing. Lead it to the sheet that is meant, or take it out.']);
  expect(await links(jobs(['HYPERLINK("Refit!A1","Open")'], "Refit"))).toEqual(['- sheet "Jobs", A3: its link has no # before "Refit!A1", so Excel looks for a file of that name. Write "#Refit!A1".']);
  const place = ["'Refit 2031'!A1"];
  expect(await links(jobs([], "Refit 2032", place), jobs([], "Refit 2031", place))).toEqual([
    '- sheet "Jobs", A3: its link leads to the sheet "Refit 2031", which is called "Refit 2032" now: a click finds nothing. Lead it to "#\'Refit 2032\'!A1".',
  ]);
});

it("says nothing of links that lead where they say, of files and pages, nor of what the old file had so", async () => {
  const right = ['HYPERLINK("#\'Refit 2031\'!A1","Open")', 'HYPERLINK("#\'"&A2&"\'!A1","Open")', 'HYPERLINK("#Jobs!A1","Open")', 'HYPERLINK("https://boats.example/#a b!A1","Open")', 'HYPERLINK("[Bills.xlsx]Bills!A1","Open")', 'HYPERLINK("Bills.xlsx","Open")', 'HYPERLINK("#"&B9&"!A1","Open")'];
  expect(await links(jobs(right))).toEqual([]);
  const dead = ['HYPERLINK("#Bills!A1","Open")', 'HYPERLINK("#Refit 2031!A1","Open")'];
  expect(await links(jobs([...dead, 'HYPERLINK("#Jobs!A1","Open")']), jobs(dead))).toEqual([]);
});
