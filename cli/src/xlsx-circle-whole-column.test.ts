// A formula that adds up the whole column or row it stands in reads its own cell: Excel warns of a circular reference
// and shows 0. The save refuses it, as it does one whose range takes its own cell in, and takes one that names the
// column for its place alone.
import { writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** What the save of a new workbook says whose sheet holds two weights and this formula under them. */
async function saved(formula: string): Promise<{ exit: number; text: string }> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Ballast.xlsx");
  await runAo(["new", file], { PATH: "" });
  writeFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), `1 | Stone | Weight\n2 | Marl | 40\n3 | Basalt | 55\n5 | All | ${formula}\n`);
  return runAo(["save", file], { PATH: "" });
}

it("refuses a formula that adds up the whole column or row it stands in, and takes one that asks where it stands", async () => {
  for (const formula of ["=SUM(B:B)", "=SUM(B2:B5)", "=COUNT(5:5)"]) {
    const { exit, text } = await saved(formula);
    expect(exit, formula).not.toBe(0);
    expect(text, formula).toContain("B5");
  }
  expect((await saved("=SUM(B2:B3)+COLUMNS($A:B)")).exit).toBe(0);
});
