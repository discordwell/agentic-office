// What is handed over of a workbook (xlsx/left-faults.ts): a cell that shows an error, figures shown as ###, text cut
// off, new rows no total counts, a chart over filled cells, each with its cells, what a reader sees and what to write.
// A fault stays in the record through saves that do not touch it, as it is then, and goes with the save that mends it.
// Faults the file came with are none of them, where rows put in above them move them too.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const ao = (...args: string[]): Promise<{ exit: number; text: string }> => runAo(args, NO_RENDERER);

/** Sheet "Hives": jars and price a hive with their product, the third of them divided by an empty cell, and a total of
 * the jars from row `first` on. */
function hives(first = 2): XSheet {
  const s = new XSheet("Hives");
  s.cols.push({ min: 1, max: 1, width: 14 }, { min: 2, max: 5, width: 10 });
  s.line(1, 1, [{ v: "Hive" }, { v: "Jars" }, { v: "Price" }, { v: "Takings" }]);
  for (const [k, name] of ["Alder", "Bramble", "Clover"].entries())
    s.line(k + 2, 1, [{ v: name }, { v: 10 * (k + 1) }, { v: 4 }, { f: `B${k + 2}*C${k + 2}`, v: 40 * (k + 1) }]);
  s.line(6, 1, [{ v: "Total" }, { f: `SUM(B${first}:B4)`, v: first === 2 ? 60 : 50 }]);
  s.line(8, 1, [{ v: "Per frame" }, { f: "B2/C8", v: { error: "#DIV/0!" } }]);
  return s;
}

/** Changes the sheet's lines in the folder and saves. */
async function save(file: string, edit: (text: string) => string): Promise<string> {
  const path = join(`${file}.ao`, "sheets/Hives.md");
  const text = readFileSync(path, "utf8");
  const now = edit(text);
  expect(now).not.toBe(text);
  writeFileSync(path, now);
  return (await ao("save", file)).text;
}
const typed =
  (...cells: string[]) =>
  (text: string): string =>
    `${text.trimEnd()}\n${cells.join("\n")}\n`;

/** The faults a close names, and nothing of a book it closes. */
async function handed(file: string): Promise<string[]> {
  const { text } = await ao("close", file);
  return text.split("\n").filter((l) => /^- /u.test(l));
}

async function opened(sheet = hives()): Promise<string> {
  const file = bookFile("Honey.xlsx", [sheet]);
  expect((await ao("open", file)).exit).toBe(0);
  return file;
}

describe("the faults of a workbook handed over", () => {
  it("are an error and text cut off, with the cells, what is seen and what to write", async () => {
    const file = await opened();
    await save(file, typed("F2: =D2/E2", "A12: Jars returned by the shop in Port Lorne", "B12: 7"));
    expect(await handed(file)).toEqual([
      '- sheet "Hives", F2: shows #DIV/0! in place of a value, as Hives!E2 is empty. In sheets/Hives.md fill Hives!E2, or mend the formula of F2, `=D2/E2`.',
      '- sheet "Hives", A12: shows its text cut off by the next cell. It stands under the table A1:D4, whose column A stays 14 wide: on a row that holds nothing else it shows whole.',
    ]);
  });

  // The total leaves the first hive out, so a save cannot tell which hives it is for and does not grow it.
  it("are figures in a column made too narrow, and a row no total counts", async () => {
    const file = await opened(hives(3));
    const path = join(`${file}.ao`, "format.md");
    const looks = readFileSync(path, "utf8").replace("B:E 10", "B 10 · C 3 · D:E 10");
    writeFileSync(path, `${looks.trimEnd()}\nC2:C4: number #,##0.00\n`);
    await save(file, typed("A5: Dogwood", "B5: 40"));
    expect(await handed(file)).toEqual([
      "- sheet \"Hives\", C2, C3, C4: show ###, not their values. Width 6 shows them (it is 3): set C 6 on format.md's widths line.",
      '- sheet "Hives", row 5: no total counts it. B6 totals B3:B4, which ends right above it; to count it, make that B3:B5.',
    ]);
  });

  it("stay while saves leave them, and go with the save that mends them", async () => {
    const file = await opened();
    await save(file, typed("F2: =D2/E2", "F3: =D3/E3"));
    await save(file, typed("A14: Counted at the gate"));
    await save(file, typed("E2: 2"));
    expect(await handed(file)).toEqual([
      '- sheet "Hives", F3: shows #DIV/0! in place of a value, as Hives!E3 is empty. In sheets/Hives.md fill Hives!E3, or mend the formula of F3, `=D3/E3`.',
    ]);
  });

  it("are none the file came with, nor any in a clean book", async () => {
    const file = await opened();
    await save(file, (t) => t.replace(/^1 \| Hive/mu, "+ | Counted in May |  |  | \n$&"));
    expect(await handed(file)).toEqual([]);
  });
});
