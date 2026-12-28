// A number format named on a column insert is the new column's own look as well as its data cells': a value typed
// later in the column, below the data, shows in that format, as it does in a column given the format whole.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Skeps": three skeps and their combs. */
function skeps(): Uint8Array {
  const s = new XSheet("Skeps");
  s.line(1, 1, [{ v: "Skep" }, { v: "Combs" }]);
  s.line(2, 1, [{ v: "north" }, { v: 9 }]);
  s.line(3, 1, [{ v: "south" }, { v: 7 }]);
  s.line(4, 1, [{ v: "west" }, { v: 8 }]);
  return writeXlsx({ title: "Skeps", sheets: [s], names: [], date1904: false });
}

/** The number format code of cell (row, col) of the saved file's first sheet, and of its column's own look. */
function codes(file: string, row: number, col: number): { cell: string; column: string } {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  const code = (xf: number | null | undefined): string =>
    xf == null ? "none" : (m.model.styles.classOf(xf as never)?.numberFormat.code ?? "none");
  return { cell: code(s?.cells.get(row, col)?.xf), column: code(s?.cols.get(col)?.xf) };
}

it("gives the new column the format, so a value typed below the data shows in it", async () => {
  const file = written("Skeps.xlsx", skeps());
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const sheet = join(`${file}.ao`, "sheets", "Skeps.md");
  const insert = 'insert 1 column after B · header "Wax" · number 0.00';
  writeFileSync(sheet, `${readFileSync(sheet, "utf8").trimEnd()}\n${insert}\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  const data = codes(file, 3, 3);
  writeFileSync(sheet, `${readFileSync(sheet, "utf8").trimEnd()}\nC9: 2.5\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  expect({ data, below: codes(file, 9, 3) }).toEqual({
    data: { cell: "0.00", column: "0.00" },
    below: { cell: "0.00", column: "0.00" },
  });
});
