// Two things the folder has no line for: rows sorted by the order of their lines, and a sheet copied by a word on
// its line in book.md. Each is refused with the lines that do it, and those lines, written so, are saved.
import { copyFileSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Larder" opened: four crocks with what each holds, its price and, by a formula, its outlay. */
async function opened(): Promise<{ file: string; sheet: string }> {
  const s = new XSheet("Larder");
  s.line(1, 1, ["Crock", "Held", "Price", "Outlay"].map((v) => ({ v })));
  const rows = [["Tureen", 4, 2], ["Cruet", 7, 3], ["Ramekin", 5, 9], ["Ladle", 6, 1]] as const;
  for (const [k, [v, held, price]] of rows.entries())
    s.line(k + 2, 1, [{ v }, { v: held }, { v: price }, { f: `B${k + 2}*C${k + 2}`, v: held * price }]);
  const file = bookFile("Larder.xlsx", [s]);
  await runAo(["open", file], NO_RENDERER);
  return { file, sheet: join(`${file}.ao`, "sheets/Larder.md") };
}

const rowsOf = (path: string): string[] =>
  readFileSync(path, "utf8").split("\n").filter((l) => /^[2-5] \|/u.test(l));
const byName = (a: string, b: string): number => (a.slice(4) < b.slice(4) ? -1 : 1);

/** The sheet's file with its four row lines as `order` gives them. */
function sorted(sheet: string, order: (rows: string[]) => string[]): void {
  const rows = rowsOf(sheet);
  const text = readFileSync(sheet, "utf8");
  writeFileSync(sheet, text.replace(rows.join("\n"), order(rows).join("\n")));
}

it("says how to sort rows whose lines were moved, and rows sorted so are saved", async () => {
  const { file, sheet } = await opened();
  const was = readFileSync(sheet, "utf8");
  sorted(sheet, (rows) => rows.toSorted(byName));
  const refused = await runAo(["save", file], NO_RENDERER);
  expect(refused.exit).toBe(1);
  expect(refused.text).toContain("To sort rows, leave the numbers in their order and move what stands after each number");
  writeFileSync(sheet, was);
  sorted(sheet, (rows) => rows.toSorted(byName).map((l, k) => `${k + 2}${l.slice(1)}`));
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit, saved.text).toBe(0);
  expect(rowsOf(sheet)).toEqual([
    "2 | Cruet | 7 | 3 | → 21",
    "3 | Ladle | 6 | 1 | → 6",
    "4 | Ramekin | 5 | 9 | → 45",
    "5 | Tureen | 4 | 2 | → 8",
  ]);
});

it("says how to copy a sheet asked for by a word on its line, and one copied so is saved", async () => {
  const { file, sheet } = await opened();
  const book = join(`${file}.ao`, "book.md");
  const was = readFileSync(book, "utf8");
  writeFileSync(book, `${was.trimEnd()}\n2. Scullery · copy of Larder\n`);
  const refused = await runAo(["save", file], NO_RENDERER);
  expect(refused.exit).toBe(1);
  expect(refused.text).toContain("write the line as `Scullery` alone, copy sheets/Larder.md to sheets/Scullery.md");
  writeFileSync(book, `${was.trimEnd()}\nScullery\n`);
  const copy = join(`${file}.ao`, "sheets/Scullery.md");
  copyFileSync(sheet, copy);
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit, saved.text).toBe(0);
  expect(rowsOf(copy)).toEqual(rowsOf(sheet));
});
