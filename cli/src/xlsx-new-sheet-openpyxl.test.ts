// A sheet added to a workbook openpyxl wrote (testing/other-tools.py made it): the workbook part binds the relationships
// prefix on each <sheet> alone, so the new sheet's line needs the binding too; and a workbook with no names holds an
// empty list of them in one tag, <definedNames/>, which the header a long sheet repeats on its pages goes into.
import { appendFileSync, readdirSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { withPart } from "./testing/book-part.ts";
import { copied, removeCopies } from "./testing/files.ts";
import { packageOf, textOf } from "./testing/parts-read.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

it("adds a sheet to a workbook openpyxl wrote", async () => {
  const file = copied(join(import.meta.dirname, "testing", "openpyxl-plain.xlsx"), "Book.xlsx");
  await runAo(["open", file], NO_RENDERER);
  const folder = `${file}.ao`;
  appendFileSync(join(folder, "book.md"), "Remarks\n");
  writeFileSync(join(folder, "sheets/Remarks.md"), "A1: Kiln relined\n");
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit, saved.text).toBe(0);
  expect(readFileSync(join(folder, "book.md"), "utf8")).toMatch(/^2\. Remarks\b/mu);
  expect(readFileSync(join(folder, "sheets/Remarks.md"), "utf8")).toContain("A1: Kiln relined");
});

const workbookPart = (file: string): string => textOf(packageOf(file), "/xl/workbook.xml");

/** openpyxl's workbook of one sheet with a note, whose list of names is empty; its folder. */
async function noted(): Promise<{ file: string; folder: string }> {
  const file = copied(join(import.meta.dirname, "testing", "openpyxl-note.xlsx"), "Book.xlsx");
  expect(workbookPart(file)).toContain("<definedNames/>");
  await runAo(["open", file], NO_RENDERER);
  return { file, folder: `${file}.ao` };
}

it("writes a new sheet longer than a page into a workbook with an empty list of names, in one save", async () => {
  const { file, folder } = await noted();
  appendFileSync(join(folder, "book.md"), "Millrace\n");
  const rows = Array.from({ length: 60 }, (_, k) => `${k + 2} | Gauge ${k + 1} | ${k * 3}`);
  writeFileSync(join(folder, "sheets/Millrace.md"), `${["1 | Gauge | Level", ...rows].join("\n")}\n`);
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit, saved.text).toBe(0);
  expect(saved.text).not.toContain("not written");
  expect(readFileSync(join(folder, "sheets/Millrace.md"), "utf8")).toContain("61 | Gauge 60 | 177");
  expect(readFileSync(join(folder, "book.md"), "utf8")).toMatch(/^2\. Millrace\b.* · prints row 1 atop each page/mu);
  expect(workbookPart(file)).toContain(
    '<definedNames><definedName name="_xlnm.Print_Titles" localSheetId="1">Millrace!$1:$1</definedName></definedNames>',
  );
});

it("sets a print area in a workbook with an empty list of names", async () => {
  const { file, folder } = await noted();
  const path = join(folder, "book.md");
  writeFileSync(path, readFileSync(path, "utf8").replace(/^(1\. .*)$/mu, "$1 · prints only A1:B2"));
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit, saved.text).toBe(0);
  expect(workbookPart(file)).toMatch(/<definedNames><definedName name="_xlnm.Print_Area" localSheetId="0">[^<]*\$A\$1:\$B\$2<\/definedName><\/definedNames>/u);
});

it("makes a table on a sheet with an empty list of tables", async () => {
  const file = copied(join(import.meta.dirname, "testing", "openpyxl-note.xlsx"), "Book.xlsx");
  const bytes = readFileSync(file);
  writeFileSync(file, withPart(bytes, "xl/worksheets/sheet1.xml", "</worksheet>", '<tableParts count="0"/></worksheet>'));
  await runAo(["open", file], NO_RENDERER);
  const folder = `${file}.ao`;
  const [name = ""] = readdirSync(join(folder, "sheets"));
  appendFileSync(join(folder, "sheets", name), "\nD1: Gauge\nE1: Level\nD2: Millrace\nE2: 3\nD3: Lock\nE3: 4\n");
  appendFileSync(join(folder, "format.md"), "\nD1:E3: table Gauges\n");
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit, saved.text).toBe(0);
  expect(textOf(packageOf(file), "/xl/worksheets/sheet1.xml")).toMatch(/<tableParts count="1"><tablePart [^>]*\/><\/tableParts>/u);
});
