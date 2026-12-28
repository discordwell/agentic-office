// A formula that reads a column of a table the workbook does not have, =SUM(Nope[Girth]), is refused by the table's
// name, with the name of a table spelled near it, as a name the workbook does not define is. It was written, held no
// value, and the receipt said only that the engine gave an error. A table the same save makes is one the book has.
import { appendFileSync, readFileSync, rmSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const TREES = "A1: Oak\nB1: Girth\nA2: North\nB2: 4\nA3: South\nB3: 6\n";

const add = (file: string, path: string, lines: string): void =>
  appendFileSync(join(`${file}.ao`, path), lines);

/** A new workbook of two oaks with their girths in A1:B3, `cells` beside them and `look` on them, saved. */
async function saved(cells: string, look: string): Promise<{ file: string; text: string }> {
  const file = written("Oaks.xlsx", new Uint8Array());
  rmSync(file);
  await runAo(["new", file], NO_RENDERER);
  add(file, "sheets/Sheet1.md", TREES + cells);
  add(file, "format.md", look === "" ? "" : `## Sheet1\nA1:B3: ${look}\n`);
  return { file, text: (await runAo(["save", file], NO_RENDERER)).text };
}

/** Whether the saved cell `row`, column D, holds a formula, and its value. */
function cellD(file: string, row: number): string {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const c = m.model.sheets[0]?.cells.get(row, 4);
  if (c?.formula == null) return "no formula";
  return c.cached?.kind === "number" ? String(c.cached.n) : "no value";
}

describe("a formula that reads a table", () => {
  it("is refused by the table's name where the workbook has no such table", async () => {
    const s = await saved("D1: =SUM(Nope[Girth])\nD2: =SUM(B2:B3)\n", "");
    expect(s.text).toContain("=SUM(Nope[Girth]): not written, since the workbook has no table or name Nope");
    expect(s.text).not.toContain("the engine gave");
    expect([cellD(s.file, 1), cellD(s.file, 2)]).toEqual(["no formula", "10"]);
  });

  it("is refused with the table spelled near the name it gives", async () => {
    const s = await saved("", "table Girths");
    add(s.file, "sheets/Sheet1.md", "D1: =SUM(Girhts[Girth])\nD2: =SUM(Girths[Girth])\n");
    const text = (await runAo(["save", s.file], NO_RENDERER)).text;
    expect(text).toContain("the workbook has no table or name Girhts: did you mean Girths");
    expect([cellD(s.file, 1), cellD(s.file, 2)]).toEqual(["no formula", "10"]);
  });

  it("is written where the same save makes the table, by the name given or the one a table takes", async () => {
    const named = await saved("D1: =SUM(Girths[Girth])\n", "table Girths");
    const unnamed = await saved("D1: =SUM(Table1[Girth])\n", "table");
    expect([cellD(named.file, 1), cellD(unnamed.file, 1)]).toEqual(["10", "10"]);
  });
});

it("is written beside a formula that spills, which alone is refused, in the save that makes the table", async () => {
  const s = await saved("D1: =SORT(A2:A3)\nD2: =SUM(Girths[Girth])\n", "table Girths");
  expect(s.text).toContain("D1 (empty) → =SORT(A2:A3): not written, since its answer fills several cells");
  expect(s.text).not.toContain("the workbook has no table or name");
  expect([cellD(s.file, 1), cellD(s.file, 2)]).toEqual(["no formula", "10"]);
});
