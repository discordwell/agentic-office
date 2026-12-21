// A save that renames a sheet in book.md says of its cells what it says on a sheet it does not rename: a text the
// save wrote that its next cell cuts off is named by its cell, with the width that shows it whole, and a fill says
// what its cells show. The edits name the sheet as laid out; the saved book, by its new name.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const LONG = "Ovenrota: should match the firing log (a gap means a row is missing above)";
const CELLS = ["A1: firings", "A2: 1", "A3: 2", "B2:B3: =A2*2", `A7: ${LONG}`, "B7: 4"];

/** A new workbook whose sheet is named `name` in the save that writes CELLS and widths A 30: its receipt. */
async function saved(name: string): Promise<string[]> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Kilnbook.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const folder = `${file}.ao`;
  writeFileSync(join(folder, "book.md"), `1. ${name}\n`);
  if (name !== "Sheet1") rmSync(join(folder, "sheets/Sheet1.md"));
  writeFileSync(join(folder, `sheets/${name}.md`), `${CELLS.join("\n")}\n`);
  const looks = join(folder, "format.md");
  writeFileSync(looks, readFileSync(looks, "utf8").replace("## Sheet1", `## ${name}\nwidths: A 30`));
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(0);
  return r.text.split("\n");
}

const lineOf = (lines: readonly string[], has: string): string => lines.find((l) => l.includes(has)) ?? "";

it("names the cut-off cell and the width that shows it on a sheet the same save renames", async () => {
  const kept = lineOf(await saved("Sheet1"), "column A:");
  const renamed = lineOf(await saved("Ovenrota"), "column A:");
  expect(kept).toMatch(/^- Sheet1 column A: A7, which this save wrote, shows its text cut off by the next cell; width \d+ /u);
  expect(renamed).toBe(kept.replace("Sheet1", "Ovenrota"));
});

it("says what a fill shows on a sheet the same save renames", async () => {
  const fill = lineOf(await saved("Ovenrota"), "B2:B3 filled with");
  expect(fill).toMatch(/, and they show "2" and "4"$/u);
});
