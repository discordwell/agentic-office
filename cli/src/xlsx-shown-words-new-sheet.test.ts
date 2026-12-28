// On a sheet a save adds, a look line that states a size format.md shows beside a word a save sets (a number format)
// is written whole: its cells take the whole look of another sheet's cell that has that size, and the number format
// over it. It was written and listed as not written at once, "no cell of the workbook has the whole look asked",
// though the saved cells held the size from the line above it.
import { appendFileSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { COMMAND_ENV, savedByCommand } from "./testing/command.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

/** Sheet "Tithe": barns and their sheaves, every cell in size 9. */
function tithe(): XSheet {
  const s = new XSheet("Tithe");
  const small = { font: { size: 9 } };
  s.line(1, 1, [{ v: "Barn", s: small }, { v: "Sheaves", s: small }]);
  s.line(2, 1, [{ v: "North", s: small }, { v: 40, s: small }]);
  s.line(3, 1, [{ v: "South", s: small }, { v: 25, s: small }]);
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

it("writes a new sheet's line of a shown size and a number format whole, and lists it once", async () => {
  const file = bookFile("Tithe.xlsx", [tithe()]);
  await runAo(["open", file], COMMAND_ENV);
  const folder = `${file}.ao`;
  appendFileSync(join(folder, "book.md"), "2. Ledge\n");
  writeFileSync(
    join(folder, "sheets", "Ledge.md"),
    ["A1: Mill", "B1: Sacks", "A2: Upper", "B2: 12.5", "A3: Lower", "B3: 7.25", ""].join("\n"),
  );
  appendFileSync(
    join(folder, "format.md"),
    "## Ledge\nA1:B3: size 9\nB2:B3: number 0.0 · size 9\n",
  );
  const saved = await savedByCommand(file);
  expect({
    refused: saved.text.includes("Not written"),
    lines: saved.text.split("\n").filter((l) => l.includes("number 0.0 · size 9")).length,
    head: lookOf(file, "Ledge", 1, 2),
    figures: [lookOf(file, "Ledge", 2, 2), lookOf(file, "Ledge", 3, 2)],
  }).toEqual({ refused: false, lines: 1, head: "9 · General", figures: ["9 · 0.0", "9 · 0.0"] });
});
