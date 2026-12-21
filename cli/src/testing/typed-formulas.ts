// Formulas typed into a new workbook beside cells of the test's own, and what a save of it stores for each.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { expect } from "vitest";
import { runAo } from "../cli.ts";
import { modelOf } from "../xlsx/layout.ts";
import { written } from "./files.ts";

const NO_RENDERER = { PATH: "" };

export interface StoredFormulas {
  /** What each formula's cell stores, null for no value. */
  readonly values: readonly (string | number | boolean | null)[];
  readonly receipt: string;
}

/**
 * `cells` as a sheet's lines, "A1: grams", and each formula in column E, from E1 down; `exit` is what the save ends
 * with, another than 0 where it leaves a line unwritten.
 */
export async function typedFormulas(
  cells: readonly string[],
  formulas: readonly string[],
  exit = 0,
): Promise<StoredFormulas> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Book.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const lines = [...cells, ...formulas.map((f, i) => `E${i + 1}: =${f}`)];
  writeFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), `# Sheet1\n${lines.join("\n")}\n`);
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit, saved.text).toBe(exit);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const values = formulas.map((_, i) => {
    const v = m.model.sheets[0]?.cells.get(i + 1, 5)?.cached ?? null;
    if (v === null) return null;
    return v.kind === "number" ? v.n : v.kind === "text" ? v.s : v.kind === "bool" ? v.b : v.e;
  });
  return { values, receipt: saved.text };
}
