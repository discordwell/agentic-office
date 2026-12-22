// A long text in one cell that runs on over empty columns prints pages of its own across: a workbook's look says the
// pages under it are there for that text, with the change that takes them out, and gives no columns to delete, as no
// column holds what prints them.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { drawing } from "./testing/toc.ts";

afterEach(removeCopies);

const NOTE = "The hives are weighed on the first dry evening of each month, once the bees are in. ".repeat(4).trim();

/** Sheet "Hives": a title, the note in A2, and from row 4 a hundred hives of six weights each. */
function hives(): string {
  const s = new XSheet("Hives");
  s.line(1, 1, [{ v: "Hive weights" }]);
  s.line(2, 1, [{ v: NOTE }]);
  s.line(4, 1, ["Hive", "April", "May", "June", "July", "August", "September"].map((v) => ({ v })));
  for (let r = 5; r <= 104; r++) s.line(r, 1, Array.from({ length: 7 }, (_, k) => ({ v: k === 0 ? r - 4 : 20 + ((r * k) % 17) })));
  return bookFile("Hives.xlsx", [s]);
}

/** The look's note on the pages the sheet prints with no value, or undefined. */
async function note(file: string): Promise<string | undefined> {
  const look = await runAo(["look", file], drawing([["1"], ["2"]]));
  expect(look.exit).toBe(0);
  return look.text.split("\n").find((l) => /^sheet "Hives" prints \d+ pages/u.test(l));
}

it("the empty pages under a long text are said to be its own, and its way out takes them out", async () => {
  const file = hives();
  const said = (await note(file)) ?? "";
  expect(said).toMatch(/hold no value/u);
  expect(said).toMatch(/the pages past column G are there for A2's text, which runs to column [A-Z]+: /u);
  expect(said).toContain("` · one page wide` on the sheet's line in book.md");
  expect(said).not.toContain("delete columns");
  await runAo(["open", file], {});
  const book = join(`${file}.ao`, "book.md");
  writeFileSync(book, readFileSync(book, "utf8").replace(/^1\. Hives.*$/mu, "1. Hives · one page wide"));
  expect((await runAo(["save", file], {})).exit).toBe(0);
  expect(await note(file)).toBeUndefined();
});
