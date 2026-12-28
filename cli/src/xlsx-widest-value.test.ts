// A column whose numbers a save writes is widened for the widest of them, wherever it stands: one that is a little too
// wide above a longer one had the column widened for itself alone, and the longer one showed "###".
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { narrowColumns } from "@agentic-office/service/core/regions";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** A new book saved with `lines` in its sheet's file: the receipt, column B's width and how many columns show "###". */
async function saved(
  lines: readonly string[],
  widths?: string,
): Promise<{ receipt: string; width: number | null; narrow: number }> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Larder.xlsx");
  await runAo(["new", file], NO_RENDERER);
  writeFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), `${lines.join("\n")}\n`);
  if (widths !== undefined) writeFileSync(join(`${file}.ao`, "format.md"), `## Sheet1\nwidths: ${widths}\n`);
  const { text } = await runAo(["save", file], NO_RENDERER);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  const sheet = typeof m === "string" ? undefined : m.model.sheets[0];
  if (typeof m === "string" || sheet === undefined) throw new Error("the saved book does not open");
  return { receipt: text, width: sheet.cols.get(2)?.size ?? null, narrow: narrowColumns(m.model, sheet).length };
}

it("widens a column for the widest value the save wrote in it, below a shorter one that needs it wider too", async () => {
  const { receipt, narrow } = await saved(["B1: $1,234.50", "B2: $1,234,200.50", "B3: $12,000.50"]);
  expect(narrow).toBe(0);
  expect(receipt).toContain("Sheet1 column B widened from 9.14 to 14, so its values show, not ###");
  expect(receipt).not.toMatch(/shows? ###/u);
});

it("keeps a width the save's own line names", async () => {
  const { width, narrow } = await saved(["B1: $1,234.50", "B2: $1,234,200.50"], "B 10");
  expect([width, narrow]).toEqual([10, 1]);
});
