// A look line on a new column's cell in a row the same save deletes: the column is named by its new letter, the row as
// the folder shows it, and that row goes, so the look lands on no cell and the receipt says so. It went to the cell
// of the new column in the row that took the deleted row's number.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { COMMAND_ENV, savedByCommand } from "./testing/command.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

/** Sheet "Garner": a strain a row, its bushels, in C twice them, rows 2 to 5. */
function garner(): XSheet {
  const s = new XSheet("Garner");
  s.line(1, 1, [{ v: "Strain" }, { v: "Bushels" }, { v: "Groats" }]);
  const rows: [string, number][] = [
    ["Emmer", 3],
    ["Einkorn", 1],
    ["Durum", 4],
    ["Kamut", 2],
  ];
  rows.forEach(([strain, n], k) =>
    s.line(k + 2, 1, [{ v: strain }, { v: n }, { f: `B${k + 2}*2`, v: n * 2 }]),
  );
  return s;
}

/** Whether each cell of column C, rows 1 to 4 of the saved sheet, is bold. */
function boldC(file: string): boolean[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return [1, 2, 3, 4].map((row) => {
    const c = s?.cells.get(row, 3);
    return c !== undefined && m.model.styles.classOf(c.xf)?.font.bold === true;
  });
}

describe("a look line on a new column's cell in a row the save deletes", () => {
  it("lands on no cell, and the receipt says so", async () => {
    const file = bookFile("Garner.xlsx", [garner()]);
    await runAo(["open", file], COMMAND_ENV);
    const sheet = join(`${file}.ao`, "sheets", "Garner.md");
    const text = readFileSync(sheet, "utf8");
    const einkorn = "3 | Einkorn | 1 | → 2\n";
    expect(text).toContain(einkorn);
    const insert = 'insert 1 column after B · header "Winnow" · formula =B2*3';
    writeFileSync(sheet, `${text.replace(einkorn, "")}${insert}\n`);
    const format = join(`${file}.ao`, "format.md");
    writeFileSync(format, `${readFileSync(format, "utf8").replace(/\n*$/u, "\n")}C3: bold\n`);
    const saved = await savedByCommand(file);
    expect(saved.text).toContain("bold, on no cell, as the save deletes its lines");
    expect(boldC(file)).toEqual([false, false, false, false]);
  });
});
