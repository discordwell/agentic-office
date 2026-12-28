// Cells the folder showed as cell lines right under a block, written again as that block's row line: the row line is
// read against what those cell lines showed, so the same values write nothing and keep the cells, a changed one is
// written, and the cell lines' removal empties no cell the row line holds. Each result is read from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Garret": bundles with a tint and a heft, their load summed under them, and a cap under the load. */
function garret(): XSheet {
  const s = new XSheet("Garret");
  s.line(1, 1, [{ v: "bundle" }, { v: "tint" }, { v: "heft" }]);
  const rows: [string, string, number][] = [
    ["brell", "grey", 12],
    ["cowper", "rose", 19],
    ["dimmet", "jade", 8],
    ["efton", "buff", 15],
  ];
  rows.forEach(([a, b, n], k) => s.line(2 + k, 1, [{ v: a }, { v: b }, { v: n }]));
  s.line(7, 1, [{ v: "load" }, {}, { f: "SUM(C2:C5)", v: 54 }]);
  s.line(8, 1, [{ v: "cap" }, {}, { v: 80 }]);
  return s;
}

/** The value or formula each of the cells holds in the saved file, "" for none. */
function cellsOf(file: string, ...at: [number, number][]): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return at.map(([row, col]) => {
    const c = s?.cells.get(row, col);
    const v = c?.cached;
    if (c?.formula != null) return `=${c.formula.stored}`;
    return v?.kind === "number" ? String(v.n) : v?.kind === "text" ? v.s : "";
  });
}

/** The book opened; row 8's cell lines replaced by `line` as a row of the block, its heading grown over it; saved. */
async function rowWritten(line: string): Promise<[string, string]> {
  const file = bookFile("Garret.xlsx", [garret()]);
  await runAo(["open", file], NO_RENDERER);
  const sheet = join(`${file}.ao`, "sheets", "Garret.md");
  const laid = readFileSync(sheet, "utf8");
  expect(laid).toMatch(/^## A1:C7: a row a line/mu);
  expect(laid).toContain("A8: cap\nC8: 80\n");
  const text = laid
    .replace(/^## A1:C7:/mu, "## A1:C8:")
    .replace("A8: cap\nC8: 80\n", `${line}\n`);
  writeFileSync(sheet, text);
  return [(await runAo(["save", file], NO_RENDERER)).text, file];
}

describe("cell lines under a block written again as its row line", () => {
  it("keep their cells when the row line gives the same values", async () => {
    const [receipt, file] = await rowWritten("8 | cap |  | 80");
    expect(cellsOf(file, [7, 1], [7, 3], [8, 1], [8, 3])).toEqual(["load", "=SUM(C2:C5)", "cap", "80"]);
    expect(receipt).not.toContain("Not written");
    expect(receipt).not.toContain("changed under this line");
  });

  it("write the value the row line changes and keep the rest", async () => {
    const [receipt, file] = await rowWritten("8 | cap |  | 95");
    expect(cellsOf(file, [8, 1], [8, 3])).toEqual(["cap", "95"]);
    expect(receipt).toContain("C8 80 → 95");
    expect(receipt).not.toContain("Not written");
  });

  it("empty a cell the row line leaves out", async () => {
    const [, file] = await rowWritten("8 | cap");
    expect(cellsOf(file, [8, 1], [8, 3])).toEqual(["cap", ""]);
  });
});
