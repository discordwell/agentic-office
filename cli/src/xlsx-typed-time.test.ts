// A bare time typed into a cell with no number format takes the format Excel gives a typed time, h:mm or with seconds
// h:mm:ss (ECMA-376's built-in formats 20 and 21), as a typed percentage takes a percent format: 07:30 is stored as
// 0.3125 shown 7:30, not 0.3125 General, and the folder reads it back as typed. A cell that has a number format keeps
// it. Each result is read from the saved file.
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
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Bellrope.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  return file;
}

const day = (h: number, m: number, s: number): number => (h * 3600 + m * 60 + s) / 86_400;

describe("a typed time", () => {
  it("takes h:mm, or h:mm:ss with seconds, where the cell has no format, and reads back as typed", async () => {
    const file = await book();
    writeFileSync(sheetPath(file), "A1: Muster\nB1: 07:30\nB2: 18:15:20\nB3: 6:05\n");
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(cells(file, 3)).toEqual([
      `${day(7, 30, 0)} h:mm`,
      `${day(18, 15, 20)} h:mm:ss`,
      `${day(6, 5, 0)} h:mm`,
    ]);
    expect(saved.text).toContain("Sheet1!B1 and Sheet1!B3 take the number format h:mm, as typed");
    expect(saved.text).toContain("Sheet1!B2 takes the number format h:mm:ss, as typed");
    expect(readFileSync(sheetPath(file), "utf8")).toMatch(/^B1: 07:30\nB2: 18:15:20\nB3: 06:05$/mu);
    expect((await runAo(["save", file], NO_RENDERER)).text).toMatch(/^Nothing to save/u);
  });

  it("keeps the number format a cell has", async () => {
    const file = await book();
    writeFileSync(sheetPath(file), "A1: Curfew\nB1: 0.5\n");
    const format = join(`${file}.ao`, "format.md");
    writeFileSync(format, `${readFileSync(format, "utf8")}## Sheet1\nB1: number 0.00\n`);
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
    writeFileSync(sheetPath(file), readFileSync(sheetPath(file), "utf8").replace("B1: 0.50", "B1: 07:30"));
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(cells(file, 1)).toEqual([`${day(7, 30, 0)} 0.00`]);
    expect(saved.text).not.toMatch(/takes? the number format/u);
  });
});
