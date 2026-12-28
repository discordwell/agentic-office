// A value typed with a percent sign into a cell with no number format takes a percent format with the decimals typed,
// as Excel gives a typed percentage: 5% is 0.05 shown 0%, 12.5% is 0.125 shown 0.0%, and the folder reads them as
// typed. A cell that has a number format keeps it. Each result is read from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

const sheetPath = (file: string): string => join(`${file}.ao`, "sheets/Sheet1.md");

/** Each of column B's cells 1 to `n` of the saved sheet: its stored number and its number format. */
function cells(file: string, n: number): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  return Array.from({ length: n }, (_, k) => {
    const c = m.model.sheets[0]?.cells.get(k + 1, 2);
    const v = c?.cached;
    const code = c === undefined ? "" : (m.model.styles.xf(c.xf)?.code ?? "");
    return `${v?.kind === "number" ? v.n : ""} ${code}`;
  });
}

async function book(): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Tithes.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  return file;
}

describe("a typed percentage", () => {
  it("takes a percent format with its decimals where the cell has none, and reads back as typed", async () => {
    const file = await book();
    writeFileSync(sheetPath(file), "A1: Tithe\nB1: 5%\nB2: 12.5%\nB3: 0.25%\nB4: -7%\n");
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(cells(file, 4)).toEqual(["0.05 0%", "0.125 0.0%", "0.0025 0.00%", "-0.07 0%"]);
    expect(saved.text).toContain("Sheet1!B1 and Sheet1!B4 take the number format 0%, as typed");
    expect(saved.text).toContain("Sheet1!B2 takes the number format 0.0%, as typed");
    const folder = readFileSync(sheetPath(file), "utf8");
    expect(folder).toMatch(/^B1: 5%\nB2: 12\.5%\nB3: 0\.25%\nB4: -7%$/mu);
    expect((await runAo(["save", file], NO_RENDERER)).text).toMatch(/^Nothing to save/u);
  });

  it("in brackets is a loss shown in brackets, with its decimals, where it read back as (0.05)", async () => {
    const file = await book();
    writeFileSync(sheetPath(file), "A1: Tithe\nB1: (5%)\nB2: (12.5%)\n");
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(cells(file, 2)).toEqual(["-0.05 0%_);\\(0%\\)", "-0.125 0.0%_);\\(0.0%\\)"]);
    expect(readFileSync(sheetPath(file), "utf8")).toMatch(/^B1: \(5%\)\nB2: \(12\.5%\)$/mu);
    expect((await runAo(["save", file], NO_RENDERER)).text).toMatch(/^Nothing to save/u);
  });

  it("keeps the number format a cell has", async () => {
    const file = await book();
    writeFileSync(sheetPath(file), "A1: Tithe\nB1: 0.5\nB2: 12.5%\n");
    const format = join(`${file}.ao`, "format.md");
    writeFileSync(format, `${readFileSync(format, "utf8")}## Sheet1\nB1: number 0.00\n`);
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
    const lines = readFileSync(sheetPath(file), "utf8").replace("B1: 0.50", "B1: 5%").replace("B2: 12.5%", "B2: 6%");
    writeFileSync(sheetPath(file), lines);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(cells(file, 2)).toEqual(["0.05 0.00", "0.06 0.0%"]);
    expect(saved.text).not.toMatch(/takes? the number format/u);
  });
});
