// A save that renames a sheet and writes its cells names those cells, in its receipt, by the name the saved file gives
// the sheet: the dates it wrote that no source gives, a look line's sheet, a list that no longer offers what its cells
// hold. A run of cells is called dates only where the file stores them as dates; month names typed as text are said
// to be text.
import { readFileSync, renameSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** A new book whose Sheet1 is renamed `to` in book.md, its file and its format.md heading, with `more` sheets after. */
async function renamed(to: string, more: readonly string[] = []): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Duties.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const folder = `${file}.ao`;
  const book = join(folder, "book.md");
  const tabs = [`1. ${to}`, ...more.map((m, k) => `${k + 2}. ${m}`)].join("\n");
  writeFileSync(book, readFileSync(book, "utf8").replace(/^1\. Sheet1$/mu, tabs));
  renameSync(join(folder, "sheets/Sheet1.md"), join(folder, `sheets/${to}.md`));
  const format = join(folder, "format.md");
  writeFileSync(format, readFileSync(format, "utf8").replace(/^## Sheet1$/mu, `## ${to}`));
  return file;
}

const lineOf = (text: string, start: string): string | undefined =>
  text.split("\n").find((l) => l.startsWith(start));

it("names the dates it wrote by the sheet's new name, and month names typed as text as text", async () => {
  const file = await renamed("Board");
  const cells = ["A1: Term", "A2: Mar 2031", "A3: Apr 2031", "A4: May 2031", "B1: Due"];
  const days = ["B2: 2031-03-01", "B3: 2031-04-01", "B4: 2031-05-01"];
  writeFileSync(join(`${file}.ao`, "sheets/Board.md"), `${[...cells, ...days].join("\n")}\n`);

  const saved = await runAo(["save", file], NO_RENDERER);

  expect(saved.text).not.toMatch(/Sheet1!/u);
  expect(lineOf(saved.text, "- Board!A2:A4")).toBe(
    '- Board!A2:A4: 3 cells of text, not dates, "Mar 2031" to "May 2031"',
  );
  expect(lineOf(saved.text, "- Board!B2:B4")).toBe(
    '- Board!B2:B4: 3 dates, "2031-03-01" to "2031-05-01"',
  );
});

it("names a look line's sheet by its new name in a book of two sheets", async () => {
  const file = await renamed("Board", ["Spare"]);
  writeFileSync(join(`${file}.ao`, "sheets/Board.md"), "A1: Term\n");
  writeFileSync(join(`${file}.ao`, "sheets/Spare.md"), "A1: Kept\n");
  const format = join(`${file}.ao`, "format.md");
  writeFileSync(format, readFileSync(format, "utf8").replace(/^## Board$/mu, "## Board\nA1: bold"));

  const saved = await runAo(["save", file], NO_RENDERER);

  expect(saved.text).toMatch(/^- format\.md line \d+: bold \(sheet Board\)$/mu);
});

it("says a list renamed with its sheet no longer offers what a cell holds", async () => {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Duties.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const folder = `${file}.ao`;
  writeFileSync(join(folder, "sheets/Sheet1.md"), "A1: Shift\nA2: Late\n");
  const format = join(folder, "format.md");
  const rule = "validation A2:A9: takes one of: Early, Late";
  writeFileSync(format, readFileSync(format, "utf8").replace(/^## Sheet1$/mu, `## Sheet1\n${rule}`));
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  const book = join(folder, "book.md");
  writeFileSync(book, readFileSync(book, "utf8").replace(/^1\. Sheet1\b/mu, "1. Board"));
  renameSync(join(folder, "sheets/Sheet1.md"), join(folder, "sheets/Board.md"));
  // format.md names the sheet as laid out, before the rename.
  const now = readFileSync(format, "utf8");
  writeFileSync(format, now.replace(rule, "validation A2:A9: takes one of: Early, Night"));

  const saved = await runAo(["save", file], NO_RENDERER);

  expect(saved.text).toMatch(/the drop-down list of Board!A2:A9 does not offer what this cell holds: A2 "Late"/u);
});
