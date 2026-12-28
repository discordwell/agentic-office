// A receipt names the dates a save wrote that the workbook gives nowhere a line a column of a table, from the earliest
// to the latest, though some rows between them hold a date the workbook gives or none, and says how many differ where
// they repeat; those of rows put into a list together are one line too.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const HEAD = "Dates this save wrote that the file gives nowhere, each to check against the request:";
const DATE = { numFmt: "yyyy-mm-dd" };
/** 1 July 2031 as Excel stores it. */
const FIRST_OF_JULY = 48030;

/** The lines under the receipt's dates heading once `edit` changed the sheet's file and it was saved. */
async function dates(sheet: XSheet, edit: (text: string) => string): Promise<string[]> {
  const file = bookFile("Visits.xlsx", [sheet]);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const path = join(`${file}.ao`, "sheets", "Visits.md");
  writeFileSync(path, edit(readFileSync(path, "utf8")));
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit, saved.text).toBe(0);
  const lines = saved.text.split("\n");
  const at = lines.indexOf(HEAD);
  const end = lines.findIndex((l, i) => i > at && !l.startsWith("- "));
  return at < 0 ? [] : lines.slice(at + 1, end < 0 ? undefined : end);
}

it("a column whose months repeat, one of them the workbook's own, is one line in the order of time", async () => {
  const s = new XSheet("Visits");
  s.line(1, 1, [{ v: "Hide opened" }, { v: FIRST_OF_JULY, s: DATE }]);
  const months = ["05", "06", "07", "08", "04"];
  const rows = ["Dipper", "Wagtail", "Siskin"].flatMap((bird) => months.map((m) => [bird, `2031-${m}-01`, 4]));
  const table = [["Bird", "Month", "Seen"], ...rows].map((row, k) => `${k + 3} | ${row.join(" | ")}`);
  expect(await dates(s, (t) => `${t.trimEnd()}\n## A3:C18: a row a line\n${table.join("\n")}\n`)).toEqual([
    '- Visits!B4:B18: 12 dates, 4 different, "2031-04-01" to "2031-08-01"',
  ]);
});

it("rows put into a list together give their dates on one line", async () => {
  const s = new XSheet("Visits");
  s.line(1, 1, [{ v: "Bird" }, { v: "Day" }, { v: "Seen" }]);
  ["Dipper", "Wagtail", "Siskin", "Whinchat"].forEach((bird, k) =>
    s.line(k + 2, 1, [{ v: bird }, { v: FIRST_OF_JULY, s: DATE }, { v: 2 + k }]),
  );
  const added = ["+ | Ousel | 2031-07-19 | 1", "+ | Dipper | 2031-05-06 | 2", "+ | Siskin | 2031-06-12 | 5"];
  expect(await dates(s, (t) => t.replace("\n4 | Siskin", `\n${added.join("\n")}\n4 | Siskin`))).toEqual([
    '- Visits, rows inserted after row 3: 3 dates, "2031-05-06" to "2031-07-19"',
  ]);
});

it("days without a year, which stand in no order, are the first and the last as written", async () => {
  const s = new XSheet("Visits");
  s.line(1, 1, [{ v: "Bird" }]);
  const days = ["9 June", "3 May", "30 October"].map((d, k) => `B${k + 2}: ${d}`);
  expect(await dates(s, (t) => `${t.trimEnd()}\n${days.join("\n")}\n`)).toEqual([
    '- Visits!B2:B4: 3 cells of text, not dates, "9 June" to "30 October"',
  ]);
});

it("a date in a sentence that a formula of the same save works out is given there, and one typed alone is not", async () => {
  const s = new XSheet("Visits");
  s.line(1, 1, [{ v: "Hide opened" }, { v: FIRST_OF_JULY, s: DATE }]);
  s.line(2, 1, [{ v: "Hide shut" }, { v: FIRST_OF_JULY + 3, s: DATE }]);
  const shut = (t: string): string => t.replace(/^B2: .*$/mu, "B2: =B1+10");
  const said = "D1: Shut on 11 July, swept on 14 July\nD2: 2031-07-11";
  expect(await dates(s, (t) => `${shut(t).trimEnd()}\n${said}\n`)).toEqual([
    '- Visits!D1: "14 July"',
    '- Visits!D2: "2031-07-11"',
  ]);
});
