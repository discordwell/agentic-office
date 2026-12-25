// ao check on a sheet whose frozen rows stand as high as a laptop's screen, so that the rows under them never show
// there; and not on an ordinary heading, nor where the old file had them so.
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { withPart } from "./testing/book-part.ts";
import { copied, removeCopies, written } from "./testing/files.ts";
import { readFileSync } from "node:fs";

afterEach(removeCopies);

/** A list of tolls under a summary of ten rows, frozen down to its heading; the summary's rows this high. */
function tolls(height: number, freeze: boolean): string {
  const s = new XSheet("Tolls");
  for (let r = 1; r <= 10; r++) s.line(r, 1, [{ v: `Point ${r}` }, { v: r * 3 }]);
  s.line(11, 1, [{ v: "Barge" }, { v: "Toll" }]);
  for (let r = 12; r <= 40; r++) s.line(r, 1, [{ v: `Barge ${r}` }, { v: 40 + r }]);
  let bytes: Uint8Array = new Uint8Array(readFileSync(bookFile("Tolls.xlsx", [s])));
  const sheet = "xl/worksheets/sheet1.xml";
  for (let r = 1; r <= 10; r++) bytes = withPart(bytes, sheet, `<row r="${r}"`, `<row r="${r}" ht="${height}" customHeight="1"`);
  if (freeze) bytes = withPart(bytes, sheet, "<sheetData", '<sheetViews><sheetView workbookViewId="0"><pane ySplit="11" topLeftCell="A12" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><sheetData');
  return written("Tolls.xlsx", bytes);
}
async function findings(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ") && l.includes("frozen"));
}

it("names frozen rows that leave no room for the rows under them", async () => {
  const was = tolls(45, false);
  expect(await findings(tolls(45, true), was)).toEqual([
    '- sheet "Tolls": its first 11 rows are frozen and stand 465 points high together, as much as a laptop shows of a sheet: the rows under them cannot be scrolled into sight there. Take the freeze off (openpyxl: sheet.freeze_panes = None), or freeze fewer rows.',
  ]);
  expect(await findings(tolls(15, true), was)).toEqual([]);
  const so = tolls(45, true);
  expect(await findings(so, copied(so, "was.xlsx"))).toEqual([]);
});
