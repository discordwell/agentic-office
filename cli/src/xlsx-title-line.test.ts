// A `# Kiln costs` line at the head of a new sheet's file is its title, written in A1 where no line writes in row 1;
// where one does, the line is left out of the receipt, which called each kept by no save. Words that read as no title
// are still said, as is a line of the writer's own on a sheet that held cells (xlsx-own-comment-line.test.ts).
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** A new workbook whose sheet file is `lines`, saved: the receipt, and the sheet file laid out anew. */
async function saved(lines: string): Promise<{ text: string; sheet: string }> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Kiln.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const sheet = join(`${file}.ao`, "sheets/Sheet1.md");
  writeFileSync(sheet, lines);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(0);
  return { text: r.text, sheet: readFileSync(sheet, "utf8") };
}

it("writes the title of a new sheet's file in A1 where no line writes in row 1", async () => {
  const { text, sheet } = await saved("# Kiln costs by firing\n\n3 | Firing | Cost\n4 | Biscuit | 41\n5 | Glaze | 57\n");
  expect(text).toMatch(/^- sheets\/Sheet1\.md line 1: A1 \(empty\) → Kiln costs by firing$/mu);
  expect(text).not.toContain("kept by no save");
  expect(sheet).toMatch(/^(?:A1: |1 \| )Kiln costs by firing$/mu);
});

it.each([
  ["A1", "# Kiln costs\nA1: Costs of each firing\nA3: Firing\nB3: Cost\nA4: Biscuit\nB4: 41\n"],
  ["a row line for row 1", "# Kiln: what each firing costs. Change column B only.\n1 | Firing | Cost\n2 | Biscuit | 41\n"],
  ["another cell of row 1", "# Kiln costs\nB1: Cost\nA2: Biscuit\nB2: 41\n"],
])("says nothing of it where a line writes %s", async (_, lines) => {
  const { text, sheet } = await saved(lines);
  expect(text).not.toContain("kept by no save");
  expect(sheet).not.toContain("Kiln");
});

it("says what becomes of a line that reads as no title, and takes the name every new sheet has for none", async () => {
  const long = "# Counted by hand on the last day of the month. Ask before you change it.";
  expect((await saved(`${long}\nA3: Firing\nB3: 12\n`)).text).toContain(`${long}: kept by no save`);
  const named = await saved("# Sheet1\nA3: Firing\nB3: 12\n");
  expect(named.text).not.toContain("# Sheet1");
  expect(named.sheet).not.toMatch(/^A1: /mu);
});
