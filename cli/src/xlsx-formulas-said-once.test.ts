// A receipt says a formula once: one that goes on with the column's own, which the sheet's range line shows, names the
// cell it goes on from, and the formulas typed on new rows that the insert had filled them with are said in one line.
// Another formula is said whole.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "./xlsx/layout.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const hire = (row: number): string => `=ROUND(B${row}*C${row}*IF(B${row}>5,0.9,1),2)`;
const tax = (row: number): string => `=ROUND(D${row}*1.2,2)`;
const sheetOf = (file: string): string => join(`${file}.ao`, "sheets", "Sheet1.md");

/** A new workbook of eight punts' hire, D2:D9 and E2:E9 each filled with a formula. */
async function punts(): Promise<string> {
  const file = written("Punts.xlsx", new Uint8Array());
  rmSync(file);
  await runAo(["new", file], NO_RENDERER);
  const lines = ["A1: Punt", "B1: Days", "C1: Rate", "D1: Hire", "E1: With tax", `D2:D9: ${hire(2)}`, `E2:E9: ${tax(2)}`];
  for (let row = 2; row <= 9; row++) lines.push(`A${row}: Punt ${row}`, `B${row}: ${row}`, `C${row}: 4.5`);
  writeFileSync(sheetOf(file), `${lines.join("\n")}\n`);
  await runAo(["save", file], NO_RENDERER);
  return file;
}

/** The sheet's lines as `change` makes them, saved: the receipt. */
async function saved(file: string, change: (lines: string[]) => string[]): Promise<string> {
  const was = readFileSync(sheetOf(file), "utf8").trimEnd().split("\n");
  writeFileSync(sheetOf(file), `${change(was).join("\n")}\n`);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit, r.text).toBe(0);
  return r.text;
}
function formulas(file: string, rows: readonly number[]): (string | undefined)[][] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const cells = m.model.sheets[0]?.cells;
  return rows.map((row) => [4, 5].map((col) => cells?.get(row, col)?.formula?.stored));
}
const asWritten = (rows: readonly number[]): string[][] => rows.map((r) => [hire(r).slice(1), tax(r).slice(1)]);
const NEW = [10, 11, 12];

describe("a save's receipt of formulas that go on with a column's own", () => {
  it("says in one line that new rows took those their lines give", async () => {
    const file = await punts();
    const text = await saved(file, (was) => [...was, ...NEW.map((r) => `+ | Skiff ${r} | ${r} | 5 | ${hire(r)} | ${tax(r)}`)]);
    expect(formulas(file, NEW)).toEqual(asWritten(NEW));
    expect(text).toMatch(/lines \d+ to \d+: the formulas in columns D and E are those of the rows beside/u);
    expect(text).not.toContain("ROUND(");
  });

  it("names the cell above that rows written by number, and ranges made longer, go on from", async () => {
    const rows = await punts();
    const text = await saved(rows, (was) => [...was, ...NEW.map((r) => `${r} | Skiff ${r} | ${r} | 5 | ${hire(r)} | ${tax(r)}`)]);
    expect(formulas(rows, NEW)).toEqual(asWritten(NEW));
    expect(text).toContain("D12 (empty) → the formula of D9, carried down; E12 (empty) → the formula of E9, carried down");
    expect(text).not.toContain("ROUND(");

    const ranges = await punts();
    const cells = NEW.flatMap((r) => [`A${r}: Skiff ${r}`, `B${r}: ${r}`, `C${r}: 5`]);
    const longer = await saved(ranges, (was) => [...was.map((l) => l.replace(/^([DE])2:\1(?:9):/u, "$12:$112:")), ...cells]);
    expect(formulas(ranges, NEW)).toEqual(asWritten(NEW));
    expect(longer).toContain('D10:D12 filled with the formula of D9, carried down, and they show "45", "49.5" and "54"');
    expect(longer).not.toContain("ROUND(");
  });

  it("says another formula whole, and the first of a column that had none", async () => {
    const file = await punts();
    const text = await saved(file, (was) => [...was, `10 | Skiff | 3 | 5 | =B10*C10 | ${tax(10)}`, "F2: =E2/2", "F3: =E3/2"]);
    expect(text).toContain('D10 (empty) → =B10*C10, reading B "Days", C "Rate"; E10 (empty) → the formula of E9, carried down');
    expect(text).toContain("F2 (empty) → =E2/2");
    expect(text).toContain("F3 (empty) → the formula of F2, carried down");
  });
});
