// A look line of format.md read for what it says and no more: a test of what cells may hold is no number format made of
// its words, a row named before the colon takes every look after it, and the receipt names only the words it wrote.
import { appendFileSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

/** Sheet "Kilns": three kilns, their firings and what they burn, saved with a line more in format.md. */
async function typed(line: string) {
  const s = new XSheet("Kilns");
  s.line(1, 1, ["Kiln", "Firings", "Fuel"].map((v) => ({ v })));
  [["Bottle", 4, "Ash"], ["Climbing", 9, "Oak"], ["Raku", 2, "Ash"]].forEach((r, k) => s.line(k + 2, 1, r.map((v) => ({ v }))));
  const file = bookFile("Kilns.xlsx", [s]);
  await runAo(["open", file], { PATH: "" });
  appendFileSync(join(`${file}.ao`, "format.md"), `\n## Kilns\n${line}\n`);
  const out = await runAo(["save", file], { PATH: "" });
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const [sheet] = m.model.sheets;
  if (sheet === undefined) throw new Error("no sheet");
  const xf = sheet.cells.get(2, 2)?.xf;
  return { ...out, sheet, number: xf === undefined ? null : m.model.styles.classOf(xf)?.numberFormat.code, looks: readFileSync(join(`${file}.ao`, "format.md"), "utf8") };
}

describe("what a number may be", () => {
  it.each(["B2:B4: whole number between 0 and 100", "B2:B4: number between 0 and 100"])("`%s` is refused and writes no format", async (line) => {
    const { exit, text, sheet, number } = await typed(line);
    expect(exit).toBe(1);
    expect(text).toContain("Not ");
    expect(sheet.validations).toEqual([]);
    expect(number).toBe("General");
  });
});

it("a row named before the colon takes the looks after it", async () => {
  const { exit, text, looks } = await typed("row 1: bold · fill 1F4E79 · color white");
  expect(exit, text).toBe(0);
  expect(looks).toMatch(/^(?:A1:C1|1:1): bold · color FFFFFF · fill 1F4E79$/mu);
});

it("says as written only the words that are", async () => {
  const { exit, text } = await typed("A1:C1: bold · sparkly");
  expect(exit).toBe(1);
  expect(text).toMatch(/^- format\.md line \d+: bold$/mu);
  expect(text).toContain('"sparkly" is no word of a look');
});
