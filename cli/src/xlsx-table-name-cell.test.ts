// A table's name that reads as a cell in a formula, as Q1 or R1C1 does, or as TRUE, is one Excel repairs the file for: a
// line that gives such a name is refused with a name to write, and a name that only begins so is taken, in the letters of
// any script, which a formula then reads.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** A1:B4 made a table called `name`: what the save says, and the saved file with its tables. */
async function called(name: string): Promise<{ file: string; text: string; tables: string[] }> {
  const s = new XSheet("Catch");
  s.line(1, 1, [{ v: "Boat" }, { v: "Creels" }]);
  for (let row = 2; row <= 4; row++) s.line(row, 1, [{ v: `Boat ${row}` }, { v: row }]);
  const file = bookFile("Catch.xlsx", [s]);
  await runAo(["open", file], NO_RENDERER);
  const format = join(`${file}.ao`, "format.md");
  writeFileSync(format, `${readFileSync(format, "utf8").trimEnd()}\nA1:B4: table ${name}\n`);
  const { text } = await runAo(["save", file], NO_RENDERER);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  return { file, text, tables: m.model.sheets[0]?.tables.map((t) => t.name) ?? [] };
}

describe("a table's name", () => {
  it.each(["R1C1", "r", "C", "R2", "RC", "R5C", "True", "Q1", "FY27"])("%s reads as a cell or a value, and is refused", async (name) => {
    const { text, tables } = await called(name);
    expect(tables).toEqual([]);
    expect(text).toContain(`"${name}" reads as a cell or a value in a formula, and no table is called so; a name like ${name}_table`);
  });

  it.each(["R1C1_table", "Rates", "Crates", "C_2027", "Trues", "Körbe", "Pêches_2027", "Ловля", "漁獲"])("%s is taken", async (name) => {
    expect((await called(name)).tables).toEqual([name]);
  });

  it("Körbe is read by a formula over its column", async () => {
    const { file } = await called("Körbe");
    await runAo(["open", file], NO_RENDERER);
    const sheet = join(`${file}.ao`, "sheets", "Catch.md");
    writeFileSync(sheet, `${readFileSync(sheet, "utf8").trimEnd()}\nD1: =SUM(Körbe[Creels])\n`);
    await runAo(["save", file], NO_RENDERER);
    const m = modelOf(new Uint8Array(readFileSync(file)));
    expect(typeof m === "string" ? m : m.model.sheets[0]?.cells.get(1, 4)?.cached).toMatchObject({ kind: "number", n: 9 });
  });
});
