// ao check on a sheet put into a workbook whose days a script copied from another of its sheets as texts.
import { afterEach, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

/** Two bales a day, from 27 June 2026 on. */
const DAYS = Array.from({ length: 24 }, (_, k) => 46200 + Math.floor(k / 2));
const ISO = DAYS.map((d) => new Date(Date.UTC(2026, 5, 27 + d - 46200)).toISOString().slice(0, 10));

function sheet(name: string, days: readonly XCell[]): XSheet {
  const s = new XSheet(name);
  s.cols.push({ min: 1, max: 2, width: 16 });
  s.line(1, 1, [{ v: "Day" }, { v: "Bales" }]);
  for (const [k, day] of days.entries()) s.line(k + 2, 1, [day, { v: 40 + k }]);
  return s;
}
const baling = sheet("Baling", DAYS.map((v) => ({ v, s: { numFmt: "dd/mm/yyyy" } })));

async function lines(...put: readonly XSheet[]): Promise<string[]> {
  const { text } = await runAo(["check", bookFile("Baling, reckoned.xlsx", [baling, ...put]), "--against", bookFile("Baling.xlsx", [baling])], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("the days there are texts"));
}

it("names the days of a new sheet that are texts where another sheet holds them as dates", async () => {
  const said =
    'the days there are texts, "2026-06-27", where sheet "Baling" holds the same days as dates: a filter by month and a count of those after a day pass them over. Write them as dates (openpyxl: the cell\'s own value, or a datetime.date, not a string), in the format of the sheet they come from.';
  expect(await lines(sheet("Workings", ISO.map((v) => ({ v }))))).toEqual([`- sheet "Workings", A2 to A25: ${said}`]);
  expect(await lines(sheet("Workings", ISO.map((d) => ({ v: `${d} 00:00:00` }))))).toHaveLength(1);
});

it("says nothing of days that no other sheet holds, of a dozen, of dates, or of cells in the Text format", async () => {
  expect(await lines(sheet("Import", ISO.map((v) => ({ v, s: { numFmt: "@" } }))))).toEqual([]);
  expect(await lines(sheet("Plan", ISO.map((d) => ({ v: d.replace("2026", "2027") }))))).toEqual([]);
  expect(await lines(sheet("Workings", ISO.slice(0, 12).map((v) => ({ v }))))).toEqual([]);
  expect(await lines(sheet("Workings", DAYS.map((v) => ({ v, s: { numFmt: "dd/mm/yyyy" } }))))).toEqual([]);
});
