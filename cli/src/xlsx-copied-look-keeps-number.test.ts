// A look line that states a size format.md shows, and names no number format, gives its cells the look of a cell that
// has that size and leaves each cell the number format it has: a date, a percentage and a date with a time typed
// under it stay a date, a percentage and a time. The copied look carried its own General over them, so the saved
// cells held bare numbers (46083, 0.125) and the folder read them so, on a sheet the save adds and in an old sheet's
// new rows alike. A line that takes its number format off still leaves the cells General.
import { appendFileSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { COMMAND_ENV, savedByCommand } from "./testing/command.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "./xlsx/layout.ts";

afterEach(removeCopies);

/** Sheet "Thole": spars and their tallies, every cell in size 9, the tallies to one decimal place. */
function thole(): XSheet {
  const s = new XSheet("Thole");
  const small = { font: { size: 9 } };
  const figure = { font: { size: 9 }, numFmt: "0.0" };
  s.line(1, 1, [{ v: "Spar", s: small }, { v: "Tally", s: small }]);
  s.line(2, 1, [{ v: "Gaff", s: small }, { v: 40, s: figure }]);
  s.line(3, 1, [{ v: "Sprit", s: small }, { v: 25, s: figure }]);
  return s;
}

/** The size and number format of cell `row`, `col` of the saved file's sheet `name`. */
function lookOf(file: string, name: string, row: number, col: number): string {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const c = m.model.sheets.find((s) => s.name === name)?.cells.get(row, col);
  const k = c === undefined ? undefined : m.model.styles.classOf(c.xf);
  return `${String(k?.font.size)} · ${String(k?.numberFormat.code)}`;
}

const TYPED = ["9 · General", "9 · yyyy-mm-dd", "9 · 0.0%", "9 · yyyy-mm-dd hh:mm"];

it.each([
  ["a size alone, set as another cell's look", "A1:D2: size 9"],
  ["a size beside a word a save sets, copied from another cell", "A1:D2: bold · size 9"],
])("keeps typed dates, percentages and times on a new sheet under %s", async (_name, line) => {
  const file = bookFile("Thole.xlsx", [thole()]);
  await runAo(["open", file], COMMAND_ENV);
  const folder = `${file}.ao`;
  appendFileSync(join(folder, "book.md"), "2. Skein\n");
  writeFileSync(
    join(folder, "sheets", "Skein.md"),
    [
      "A1: Lugger",
      "B1: 2026-03-02",
      "C1: 12.5%",
      "D1: 2026-03-02 07:30",
      "A2: Yawl",
      "B2: 2026-03-03",
      "C2: 40.5%",
      "D2: 2026-03-03 18:15",
      "",
    ].join("\n"),
  );
  appendFileSync(join(folder, "format.md"), `## Skein\n${line}\n`);
  const saved = await savedByCommand(file);
  const sheet = readFileSync(join(folder, "sheets", "Skein.md"), "utf8");
  expect({
    refused: saved.text.includes("Not written"),
    first: [1, 2, 3, 4].map((col) => lookOf(file, "Skein", 1, col)),
    second: [1, 2, 3, 4].map((col) => lookOf(file, "Skein", 2, col)),
    read: ["2026-03-02", "12.5%", "2026-03-03", "40.5%"].every((v) => sheet.includes(v)),
  }).toEqual({ refused: false, first: TYPED, second: TYPED, read: true });
});

it("keeps a typed date and percentage in an old sheet's new row under a line of a size alone", async () => {
  const file = bookFile("Thole.xlsx", [thole()]);
  await runAo(["open", file], COMMAND_ENV);
  const folder = `${file}.ao`;
  appendFileSync(join(folder, "sheets", "Thole.md"), "A5: Yawl\nB5: 2026-03-02\nC5: 12.5%\n");
  appendFileSync(join(folder, "format.md"), "A5:C5: size 9\n");
  const saved = await savedByCommand(file);
  expect({
    refused: saved.text.includes("Not written"),
    row: [1, 2, 3].map((col) => lookOf(file, "Thole", 5, col)),
    said: /^- format\.md line \d+: size 9, set as A1's look, each cell's number format kept$/mu.test(
      saved.text,
    ),
  }).toEqual({ refused: false, row: ["9 · General", "9 · yyyy-mm-dd", "9 · 0.0%"], said: true });
});

it("leaves the cells General where the line takes its number format off for another cell's look", async () => {
  const s = thole();
  s.line(5, 1, [{ v: "Reef", s: { font: { size: 14 } } }]);
  const file = bookFile("Thole.xlsx", [s]);
  await runAo(["open", file], COMMAND_ENV);
  const path = join(`${file}.ao`, "format.md");
  const was = readFileSync(path, "utf8");
  const line = was.split("\n").find((l) => l.startsWith("B2:B3: "));
  expect(line).toBe("B2:B3: number 0.0 · size 9");
  writeFileSync(path, was.replace("B2:B3: number 0.0 · size 9", "B2:B3: size 14"));
  const saved = await savedByCommand(file);
  expect({
    refused: saved.text.includes("Not written"),
    figures: [lookOf(file, "Thole", 2, 2), lookOf(file, "Thole", 3, 2)],
    said: /^- format\.md line \d+: size 14, set as A5's whole look$/mu.test(saved.text),
  }).toEqual({ refused: false, figures: ["14 · General", "14 · General"], said: true });
});
