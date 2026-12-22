// A sheet added to a workbook openpyxl wrote (testing/other-tools.py made it): the workbook part binds the relationships
// prefix on each <sheet> alone, so the new sheet's line needs the binding too.
import { appendFileSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { copied, removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

it("adds a sheet to a workbook openpyxl wrote", async () => {
  const file = copied(join(import.meta.dirname, "testing", "openpyxl-plain.xlsx"), "Book.xlsx");
  await runAo(["open", file], NO_RENDERER);
  const folder = `${file}.ao`;
  appendFileSync(join(folder, "book.md"), "Remarks\n");
  writeFileSync(join(folder, "sheets/Remarks.md"), "A1: Kiln relined\n");
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit, saved.text).toBe(0);
  expect(readFileSync(join(folder, "book.md"), "utf8")).toMatch(/^2\. Remarks\b/mu);
  expect(readFileSync(join(folder, "sheets/Remarks.md"), "utf8")).toContain("A1: Kiln relined");
});
