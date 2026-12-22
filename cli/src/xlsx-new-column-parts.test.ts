// A new column's header, formula and number format, in a save that writes another line: what the sheet can take is
// written, beside the block's first column too, and what it cannot is said, where the column went in without it.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** The receipt and the sheet laid out again, once `line` is saved with a line that can be written. */
async function saved(line: string, table = false): Promise<{ exit: number; text: string; sheet: string }> {
  const s = new XSheet("Dyes");
  s.line(1, 1, [{ v: "Dye" }, { v: "Jars" }, { v: "Price" }]);
  ["Woad", "Madder", "Weld"].forEach((n, k) => s.line(k + 2, 1, [{ v: n }, { v: k + 1 }, { v: 4 }]));
  const columns = ["Dye", "Jars", "Price"].map((name) => ({ name }));
  if (table) s.tables.push({ name: "Vats", ref: "A1:C4", totals: false, columns });
  const file = bookFile("Dyes.xlsx", [s]);
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "sheets/Dyes.md");
  writeFileSync(path, `${readFileSync(path, "utf8")}B2: 7\n${line}\n`);
  const r = await runAo(["save", file], NO_RENDERER);
  return { exit: r.exit, text: r.text, sheet: readFileSync(path, "utf8") };
}

it.each([
  ["header Tax · formula =SUM(", /=SUM\(/u],
  ["header Tax · formula =", /a formula needs more than =/u],
  ["header Tax · formula =C2*2 · number [Red", /\[Red is no number format \(a bracket is not closed/u],
  ['number 0;0;0;0;"x"', /more than four sections/u],
  ["header Tax · header Levy", /gives the new column's header twice/u],
])("a part no sheet can take is said and the column waits with it: %s", async (parts, why) => {
  const r = await saved(`insert 1 column after C · ${parts}`);
  expect(r.exit).toBe(1);
  expect(r.text).toMatch(why);
  expect(r.sheet).toContain("1 | Dye | Jars | Price\n");
  expect(r.sheet).toContain("2 | Woad | 7 | 4\n");
});

it.each([["header Tax"], ["formula =C2*2"]])("a column beside no table says that no rows take its %s", async (part) => {
  const r = await saved(`insert 1 column after H · ${part}`);
  expect(r.exit).toBe(1);
  expect(r.text).toMatch(/no rows of a table stand beside the new column/u);
  expect(r.sheet).toContain("2 | Woad | 7 | 4\n");
});

it("a column put in before a table's first takes its header and its formula", async () => {
  const r = await saved("insert 1 column before A · header Worth · formula =B2*C2");
  expect(r.exit).toBe(0);
  expect(r.sheet).toContain("1 | Worth | Dye | Jars | Price\n");
  expect(r.sheet).toContain("A2:A4: =C2*D2\n");
  expect(r.sheet).toContain("2 | → 28 | Woad | 7 | 4\n");
});

it("a column put in after an Excel table's last takes its header and its formula beside the table", async () => {
  const r = await saved("insert 1 column after C · header Worth · formula =B2*C2", true);
  expect(r.exit).toBe(0);
  expect(r.sheet).toContain("1 | Dye | Jars | Price | Worth\n");
  expect(r.sheet).toContain("D2:D4: =B2*C2\n");
});
