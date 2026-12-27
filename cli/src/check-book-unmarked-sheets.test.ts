// ao check on a workbook with a sheet that was not there, printed without the words that its other sheets print at the
// head of each page.
import { readFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { editedPart } from "./testing/book-part.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A workbook of these sheets, each with its print header. */
function punts(heads: Readonly<Record<string, string>>): string {
  const names = Object.keys(heads);
  const sheets = names.map((name) => {
    const s = new XSheet(name);
    for (const [k, [punt, fee]] of ([["Punt", "Fee"], ["Quince", 12], ["Damson", 13]] as const).entries()) s.line(k + 1, 1, [{ v: punt }, { v: fee }]);
    return s;
  });
  let bytes: Uint8Array = new Uint8Array(readFileSync(bookFile("Punts.xlsx", sheets)));
  for (const [k, head] of Object.values(heads).entries())
    if (head !== "") bytes = editedPart(bytes, `xl/worksheets/sheet${k + 1}.xml`, (xml) => xml.replace(/<pageMargins [^>]*>/u, (m) => `${m}<headerFooter><oddHeader>${head.replaceAll("&", "&amp;")}</oddHeader></headerFooter>`));
  return written("Punts.xlsx", bytes);
}
async function said(now: Readonly<Record<string, string>>, was: Readonly<Record<string, string>>): Promise<string[]> {
  const { text } = await runAo(["check", punts(now), "--against", punts(was)], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("print header"));
}

const MARK = '&R&"Aptos"&12&K000000 RESTRICTED - CLUB OFFICERS&1#';
const CLUB = "&LThe Withy Punt Club&RPage &P";

it("names a new sheet that prints without the mark of the others, or without what each of several prints", async () => {
  expect(await said({ Fees: MARK, Totals: "" }, { Fees: MARK })).toEqual([
    '- sheet "Totals": it prints without "RESTRICTED - CLUB OFFICERS", which stands in the print header of "Fees". Give it that header too (openpyxl: ws.oddHeader.right.text = "RESTRICTED - CLUB OFFICERS"; ws.oddHeader.right.size = 12).',
  ]);
  expect(await said({ Fees: CLUB, Dues: CLUB, Totals: "", Notes: "&P" }, { Fees: CLUB, Dues: CLUB })).toEqual([
    '- sheets "Totals" and "Notes": they print without "The Withy Punt Club", which stands in the print header of every other sheet. Give them that header too (openpyxl: ws.oddHeader.left.text = "The Withy Punt Club").',
  ]);
});

it("is silent where the new sheet has it, where one sheet alone or not each had words that are no mark, and for a page number", async () => {
  expect(await said({ Fees: MARK, Totals: "&CRESTRICTED - CLUB OFFICERS" }, { Fees: MARK })).toEqual([]);
  expect(await said({ Fees: CLUB, Totals: "" }, { Fees: CLUB })).toEqual([]);
  expect(await said({ Fees: CLUB, Dues: "", Totals: "" }, { Fees: CLUB, Dues: "" })).toEqual([]);
  expect(await said({ Fees: "&C&P", Dues: "&C&P", Totals: "" }, { Fees: "&C&P", Dues: "&C&P" })).toEqual([]);
});

it("says nothing of a sheet for the next year whose header has that year, and names one that has other words", async () => {
  const of = (year: number): string => `&CThe Withy Punt Club, season ${year}`;
  const old = { "Fees 2030": of(2031), Dues: of(2031) };
  expect(await said({ ...old, "Fees 2032": of(2032) }, old)).toEqual([]);
  expect(await said({ ...old, "Fees 2032": "&CSeason 2032" }, old)).toEqual([expect.stringContaining('sheet "Fees 2032": it prints without "The Withy Punt Club, season 2031"')]);
});
