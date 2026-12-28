// A range made a table keeps texts for headings, which are its columns' names, as Excel's own Format as Table leaves
// them: Excel repairs a file whose table has a number in its header row. A year, a date or a formula there becomes the
// text it shows, the receipt says so, and what reads it is worked out again. The cells are read from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Catch", A1:C4: Skiff, 2025 and =B1+1 over three rows, and in E1 whether B1 is the number 2025. */
function catches(heads: readonly (string | number)[]): string {
  const s = new XSheet("Catch");
  s.line(1, 1, heads.map((v) => ({ v })));
  if (heads.length < 3) s.put(1, 3, { f: "B1+1", v: 2026 });
  for (let row = 2; row <= 4; row++) s.line(row, 1, [{ v: `Boat ${row}` }, { v: row }, { v: row * 2 }]);
  s.put(1, 5, { f: "IF(B1=2025,1,0)", v: typeof heads[1] === "number" ? 1 : 0 });
  return bookFile("Catch.xlsx", [s]);
}

/** The workbook opened, the cells `typed` in its sheet's file, A1:C4 made the table Hauls, and saved. */
async function tabled(file: string, typed: Readonly<Record<string, string>> = {}): Promise<{ text: string; exit: number }> {
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const sheet = join(`${file}.ao`, "sheets", "Catch.md");
  for (const [at, value] of Object.entries(typed)) {
    const was = readFileSync(sheet, "utf8");
    // Three texts head a list, a line a row; where one is no text, each cell has its own line.
    const column = "ABCDE".indexOf(at[0] ?? "");
    const now = was
      .replace(new RegExp(`^${at}: .*$`, "mu"), `${at}: ${value}`)
      .replace(/^1 \| .*$/mu, (line) => line.split(" | ").map((c, k) => (k === column + 1 ? value : c)).join(" | "));
    expect(now).not.toBe(was);
    writeFileSync(sheet, now);
  }
  const format = join(`${file}.ao`, "format.md");
  writeFileSync(format, `${readFileSync(format, "utf8").trimEnd()}\nA1:C4: table Hauls\n`);
  return runAo(["save", file], NO_RENDERER);
}

/** The first row's cells, a number as itself, a formula with its value; and the names of the table's columns. */
function headed(file: string): { cells: unknown[]; columns: readonly string[] | undefined; reads: unknown } {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  const held = (col: number): unknown => {
    const input = s?.cells.get(1, col)?.input;
    return input?.kind === "text" ? input.s : input?.kind === "number" ? input.n : input;
  };
  const e = s?.cells.get(1, 5)?.cached;
  return { cells: [1, 2, 3].map(held), columns: s?.tables[0]?.columns.map((c) => c.name), reads: e?.kind === "number" ? e.n : e };
}

describe("a range whose headings are not all texts, made a table", () => {
  it("has them as the texts they show, and what reads one is worked out again", async () => {
    const file = catches(["Skiff", 2025]);
    const r = await tabled(file);
    expect(headed(file)).toEqual({ cells: ["Skiff", "2025", "2026"], columns: ["Skiff", "2025", "2026"], reads: 0 });
    expect(r.exit, r.text).toBe(0);
    expect(r.text).toContain("Catch!A1:C4 is now the table Hauls; its headings are its columns' names as text now: B1, C1 (was =B1+1)");
  });

  it("names a formula that looks for the number the heading was", async () => {
    const file = catches(["Skiff", 2025]);
    const r = await tabled(file, { E1: "=MATCH(2025,A1:C1,0)" });
    expect(r.text).toContain('Catch!B1 ("2025"): it heads a column of a table and so is text, and Catch!E1 looks for the number, so it finds nothing');
    expect(r.text).toContain("Look for the text in the formula, the word in quotes");
  });

  it("has a year typed in the same save as text", async () => {
    const file = catches(["Skiff", "Creels", "Kilos"]);
    const r = await tabled(file, { B1: "2025", C1: "2026-03-01" });
    expect(r.exit, r.text).toBe(0);
    const { cells, columns } = headed(file);
    expect(cells).toEqual(["Skiff", "2025", expect.stringContaining("26")]);
    expect(columns).toEqual(cells);
  });

  it("is not made over a formula the same save types there, and is told to write the text", async () => {
    const file = catches(["Skiff", "Creels", "Kilos"]);
    const r = await tabled(file, { C1: "=B2+2024" });
    expect(r.exit).toBe(1);
    expect(r.text).toContain("the header cell C1 holds =B2+2024, not worked out yet, and a table's header is text: write the text");
  });

  it("has one with a blank at its end without it", async () => {
    const file = catches(["Skiff", "Creels ", "Kilos"]);
    const r = await tabled(file);
    expect(headed(file)).toMatchObject({ cells: ["Skiff", "Creels", "Kilos"], columns: ["Skiff", "Creels", "Kilos"] });
    expect(r.text).toContain("its headings are its columns' names as text now: B1 (without the spaces round it)");
  });

  it("says nothing of headings that are texts", async () => {
    const r = await tabled(catches(["Skiff", "Creels", "Kilos"]));
    expect(r.exit, r.text).toBe(0);
    expect(r.text).not.toContain("its headings are");
  });
});
