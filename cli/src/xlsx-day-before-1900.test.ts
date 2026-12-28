// A day before 1 January 1900, which no workbook holds as a date, is stored as the words typed, as Excel stores it, and
// the receipt says what that means for sums and sorts; the lines beside it are written. A time no clock shows is
// refused alone. Each result is read from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Almshouse": three buildings, each with the day it was finished and its rooms. */
function almshouse(): XSheet {
  const s = new XSheet("Almshouse");
  const day = { numFmt: "yyyy-mm-dd" };
  s.line(1, 1, [{ v: "building" }, { v: "finished" }, { v: "rooms" }]);
  s.line(2, 1, [{ v: "north range" }, { v: 2193, s: day }, { v: 6 }]);
  s.line(3, 1, [{ v: "gatehouse" }, { v: 9133, s: day }, { v: 2 }]);
  s.line(4, 1, [{ v: "laundry" }, { v: 12055, s: day }, { v: 1 }]);
  return s;
}

/** The book opened, its sheet's file changed by `edit` and saved: the exit, the receipt, and what a cell stores. */
async function saved(edit: (laid: string) => string, date1904 = false) {
  const file = written("Almshouse.xlsx", writeXlsx({ title: "Almshouse", sheets: [almshouse()], names: [], date1904 }));
  await runAo(["open", file], NO_RENDERER);
  const sheet = join(`${file}.ao`, "sheets", "Almshouse.md");
  writeFileSync(sheet, edit(readFileSync(sheet, "utf8")));
  const r = await runAo(["save", file], NO_RENDERER);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const cell = (row: number, col: number): unknown => {
    const i = m.model.sheets[0]?.cells.get(row, col)?.input;
    return i?.kind === "text" ? i.s : i?.kind === "number" ? i.n : null;
  };
  return { exit: r.exit, receipt: r.text, cell, again: () => runAo(["save", file], NO_RENDERER) };
}

it("stores the day as words and writes every line beside it", async () => {
  const r = await saved((t) => `${t.trimEnd()}\nE2: 1850-03-01\nE3: 12\nE4: 1899-12-31\nE5: chapel\nE6: 1900-01-01\n`);
  expect([2, 3, 4, 5, 6].map((row) => r.cell(row, 5))).toEqual(["1850-03-01", 12, "1899-12-31", "chapel", 1]);
  expect(r.exit).toBe(0);
  expect(r.receipt).toContain(
    "stored as words, as a workbook's days begin on 1900-01-01, so a formula counts no days from them, a sum leaves them out, and a sort puts them after every date: Almshouse!E2 1850-03-01, Almshouse!E4 1899-12-31\n",
  );
});

it("stores it in a column of dates, in a new row and with a time", async () => {
  const r = await saved((t) =>
    t.replace("1925-01-01", "1788-06-24").replace(/(\n4 \| laundry .*\n?)/u, "$1+ | old well | 1699-05-02 09:30 | 0\n"),
  );
  expect([r.cell(3, 2), r.cell(5, 1), r.cell(5, 2), r.cell(5, 3)]).toEqual(["1788-06-24", "old well", "1699-05-02 09:30", 0]);
  expect(r.exit).toBe(0);
});

it("names it under a header the same save writes, as it does digits that may be a number", async () => {
  const r = await saved((t) => `${t.trimEnd()}\nE1: first tenant\nF1: rent\nE2: 1702-11-05\nF2: 1 200\n`);
  expect([r.exit, r.cell(2, 5), r.cell(2, 6)]).toEqual([0, "1702-11-05", "1 200"]);
  expect(r.receipt).toContain("puts them after every date: Almshouse!E2 1702-11-05\n");
  expect(r.receipt).toContain("stored as text, so a sum leaves it out: Almshouse!F2 1 200 (as a number: 1,200)");
});

it("says nothing of a day a leading ' keeps as text, and nothing changes at the next save", async () => {
  const r = await saved((t) => `${t.trimEnd()}\nE2: '1850-03-01\n`);
  expect([r.exit, r.cell(2, 5), r.receipt.includes("stored as words")]).toEqual([0, "1850-03-01", false]);
  expect((await r.again()).text).toContain("Nothing to save");
});

it("refuses a time no clock shows, and a day before a 1904 workbook's first, each alone", async () => {
  const r = await saved((t) => `${t.trimEnd()}\nE2: 2026-01-05 25:30\nE3: 12\nE4: 1902-05-01\nE5: chapel\n`, true);
  expect([2, 3, 4, 5].map((row) => r.cell(row, 5))).toEqual([null, 12, null, "chapel"]);
  expect(r.exit).toBe(1);
  expect(r.receipt).toMatch(/E2: 2026-01-05 25:30: 2026-01-05 25:30 is no date: write a date as 2026-01-05/u);
  expect(r.receipt).toMatch(/E4 \(empty\) → 1902-05-01: not written, since 1902-05-01 is before 1904-01-01, the first day this workbook holds: a leading ' keeps it as text\./u);
});
