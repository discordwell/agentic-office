// The words of a sheet's line in book.md that name rows and columns, the cells that print, the rows repeated atop each
// page and the panes, in a save that puts in or takes out rows or columns: they name them as the folder shows them, as
// every line does, and go with their cells; or as the save leaves the sheet, where only that ends on the list's last
// line or on its header. Taken as numbers of the new sheet, the last rows of the list did not print.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies, written } from "./testing/files.ts";
import { packageOf, textOf } from "./testing/parts-read.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Looms", eight looms under their header, saved with `words` on its line and `edit` made of its rows' lines. */
async function saved(words: string, edit: (rows: string[]) => string[], header = true): Promise<{ line: string; text: string }> {
  const s = new XSheet("Looms");
  if (header) s.line(1, 1, [{ v: "Loom" }, { v: "Weaver" }, { v: "Ells" }]);
  for (let row = 2; row <= 9; row++) s.line(row, 1, [{ v: `Loom ${row}` }, { v: `Weaver ${row}` }, { v: row * 3 }]);
  const file = bookFile("Looms.xlsx", [s]);
  await runAo(["open", file], NO_RENDERER);
  const [book, sheet] = [join(`${file}.ao`, "book.md"), join(`${file}.ao`, "sheets", "Looms.md")];
  writeFileSync(book, readFileSync(book, "utf8").replace(/^1\. Looms[^\n]*$/mu, `$& · ${words}`));
  writeFileSync(sheet, `${edit(readFileSync(sheet, "utf8").trimEnd().split("\n")).join("\n")}\n`);
  const { exit, text } = await runAo(["save", file], NO_RENDERER);
  expect(exit).toBe(0);
  const line = readFileSync(book, "utf8").split("\n").find((l) => l.startsWith("1. ")) ?? "";
  return { line, text };
}
const also = (...lines: string[]) => (rows: string[]): string[] => [...rows, ...lines];
/** A row put in right under the list's last. */
const under = (rows: string[]): string[] => rows.flatMap((l) => (l.startsWith("9 | ") ? [l, "+ | Loom 10 | Weaver 10 | 30"] : [l]));

describe("a sheet's line in book.md beside rows and columns put in or taken out", () => {
  it.each<[string, string, (rows: string[]) => string[], string]>([
    ["prints the rows put in among the list's", "prints only A1:C9", also("insert 2 rows after 4"), "prints only A1:C11"],
    ["prints them where it counts them already", "prints only A1:C11", also("insert 2 rows after 4"), "prints only A1:C11"],
    ["prints a column put in among its own", "prints only A1:C9", also("insert 1 column after B · header \"Yarn\""), "prints only A1:D9"],
    ["prints the last column where it counts the new one", "prints only A1:D9", also("insert 1 column after B · header \"Yarn\""), "prints only A1:D9"],
    ["prints a row put in under the last", "prints only A1:C9", under, "prints only A1:C10"],
    ["prints it where it counts it already", "prints only A1:C10", under, "prints only A1:C10"],
    ["prints the last row though one is taken out", "prints only A1:C9", also("delete row 4"), "prints only A1:C8"],
    ["prints it where it counts the list without that row", "prints only A1:C8", also("delete row 4"), "prints only A1:C8"],
    ["prints a title put in over the list", "prints only A1:C9", also("insert 2 rows after 0", "A1: Looms at work"), "prints only A1:C11"],
    ["repeats the header under a title put in over it", "prints row 1 atop each page", also("insert 2 rows after 0", "A1: Looms at work"), "prints row 3 atop each page"],
    ["repeats it where it is named as it is then", "prints row 3 atop each page", also("insert 2 rows after 0", "A1: Looms at work"), "prints row 3 atop each page"],
    ["keeps it in view", "frozen at B2", also("insert 2 rows after 0", "A1: Looms at work"), "frozen at B4"],
    ["keeps it in view where the panes are named as they are then", "frozen at A4", also("insert 2 rows after 0", "A1: Looms at work"), "frozen at A4"],
    ["leaves panes over rows put in further down", "frozen at A2", also("insert 2 rows after 4"), "frozen at A2"],
  ])("%s", async (_, words, edit, want) => {
    expect((await saved(words, edit)).line).toContain(want);
  });

  it("freezes and repeats a header the save puts in over a list that has none", async () => {
    const header = also("insert 1 row after 1", "A2: Loom", "B2: Weaver", "C2: Ells");
    expect((await saved("frozen at A3 · prints row 2 atop each page", header, false)).line).toContain("frozen at A3 · prints row 2 atop each page");
  });

  it("says in the receipt where the words went", async () => {
    const { text } = await saved("prints only A1:C9 · frozen at A2", also("insert 2 rows after 0", "A1: Looms at work"));
    expect(text).toContain("as the file now numbers it: prints only A1:C11 · frozen at A4");
  });
});

describe("rows taken out that a sheet repeats or prints", () => {
  /** What a save of `edit` prints and leaves of the name `name`, whose text is `formula`, on a sheet of nine rows. */
  async function without(name: string, formula: string, edit: string, tab = "Looms"): Promise<{ exit: number; text: string; left: string | null }> {
    const s = new XSheet(tab);
    for (let row = 1; row <= 9; row++) s.line(row, 1, [{ v: `Loom ${row}` }, { v: row * 3 }]);
    const file = written("Looms.xlsx", writeXlsx({ title: "Looms", sheets: [s], names: [{ name, formula, local: 0 }], date1904: false }));
    await runAo(["open", file], NO_RENDERER);
    const sheet = join(`${file}.ao`, "sheets", `${tab}.md`);
    writeFileSync(sheet, `${readFileSync(sheet, "utf8").trimEnd()}\n${edit}\n`);
    const { exit, text } = await runAo(["save", file], NO_RENDERER);
    return { exit, text, left: />([^<]*)<\/definedName>/u.exec(textOf(packageOf(file), "/xl/workbook.xml"))?.[1] ?? null };
  }

  it.each<[string, string, string, string, string | null, string]>([
    ["the header repeated atop each page", "_xlnm.Print_Titles", "Looms!$1:$1", "delete row 1", null, "gone with it: repeated in print Looms!1:1"],
    ["the header, and keeps the column repeated beside it", "_xlnm.Print_Titles", "Looms!$A:$A,Looms!$1:$1", "delete row 1", "Looms!$A:$A", "repeated in print Looms!1:1"],
    ["one area of two that print", "_xlnm.Print_Area", "Looms!$A$1:$B$3,Looms!$A$6:$B$9", "delete rows 6 to 9", "Looms!$A$1:$B$3", "print area Looms!A6:B9"],
    ["all the cells that print", "_xlnm.Print_Area", "Looms!$A$1:$B$3", "delete rows 1 to 3", null, "print area Looms!A1:B3"],
  ])("goes with %s", async (_, name, formula, edit, left, said) => {
    const done = await without(name, formula, edit);
    expect(done).toMatchObject({ exit: 0, left });
    expect(done.text).toContain(said);
  });

  it("goes with an area of a sheet whose name has a comma and brackets", async () => {
    const done = await without("_xlnm.Print_Area", "'Looms, old (2)'!$A$1:$B$3,'Looms, old (2)'!$A$6:$B$9", "delete rows 6 to 9", "Looms, old (2)");
    expect(done).toMatchObject({ exit: 0, left: "'Looms, old (2)'!$A$1:$B$3" });
  });

  it("prints a title put in over cells that print from the first row on", async () => {
    const done = await without("_xlnm.Print_Area", "Looms!$A$1:$B$9", "insert 2 rows after 0\nA1: Looms at work");
    expect(done).toMatchObject({ exit: 0, left: "Looms!$A$1:$B$11" });
  });

  it("is refused where a formula works out the cells that print", async () => {
    const done = await without("_xlnm.Print_Area", "OFFSET(Looms!$A$1,0,0,3,2)", "delete row 1");
    expect(done).toMatchObject({ exit: 1, left: "OFFSET(Looms!$A$1,0,0,3,2)" });
    expect(done.text).toContain("_xlnm.Print_Area");
  });
});
