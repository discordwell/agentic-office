// A column whose formula changes partway down, one form over the first block of rows and another from the next block
// on, or in one row alone: the sheet's file prints each formula down its column, whatever stands beside it, and a fact
// line under the header names the formulas with their rows. A column of one formula, and a subtotal, have no such line.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const COLUMNS = ["Capstan", "Hands", "Boats", "Hand rate", "Boat rate", "Hands fee", "Boats fee", "Both"];

/** One capstan's row: its two fees by `form`, and their sum. */
function capstan(s: XSheet, r: number, form: "plain" | "raised"): void {
  const [hands, boats, by, tail] = [r, r - 1, form === "raised" ? 1.2 : 1, form === "raised" ? "*(1+$B$1)" : ""];
  const [a, b] = [hands * 30 * by, boats * 40 * by];
  s.line(r, 1, [
    { v: `Capstan ${r}` },
    { v: hands },
    { v: boats },
    { v: 30 },
    { v: 40 },
    { f: `B${r}*D${r}${tail}`, v: a },
    { f: `C${r}*E${r}${tail}`, v: b },
    { f: `F${r}+G${r}`, v: a + b },
  ]);
}

/** Sheet "Towpath": a rise in B1, a header in row 3, then `rows`: each a capstan's form, a subtotal from its row, or empty. */
function towpath(rows: readonly ("plain" | "raised" | "empty" | number)[]): string {
  const s = new XSheet("Towpath");
  s.line(1, 1, [{ v: "Rise" }, { v: 0.2 }]);
  s.line(3, 1, COLUMNS.map((v) => ({ v, s: { font: { bold: true } } })));
  rows.forEach((row, k) => {
    if (typeof row === "number") {
      s.put(k + 4, 1, { v: "Subtotal" });
      s.put(k + 4, 8, { f: `SUM(H${row}:H${k + 3})`, v: 1000 });
    } else if (row !== "empty") capstan(s, k + 4, row);
  });
  return bookFile("Towpath.xlsx", [s]);
}

const sheetOf = (file: string): string => join(`${file}.ao`, "sheets/Towpath.md");

/** The lines of the sheet's file, the workbook opened. */
async function opened(file: string): Promise<string[]> {
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  return readFileSync(sheetOf(file), "utf8").trimEnd().split("\n");
}

const FOUR = (form: "plain" | "raised"): ("plain" | "raised")[] => [form, form, form, form];
const changes = (lines: readonly string[]): string[] => lines.filter((l) => l.includes("formula changes"));

describe("a column whose formula changes partway down", () => {
  it("prints each block's formula down the column, with the rows of each named under the header", async () => {
    const lines = await opened(towpath([...FOUR("plain"), 4, "empty", ...FOUR("raised"), 10]));
    expect(lines).toContain("F4:F7: =B4*D4");
    expect(lines).toContain("F10:F13: =B10*D10*(1+$B$1) → 360 | 396 | 432 | 468");
    expect(lines).toContain("G10:G13: =C10*E10*(1+$B$1) → 432 | 480 | 528 | 576");
    expect(changes(lines)).toEqual([
      "# the formula changes down columns F and G, in F: =B4*D4 in rows 4 to 7, =B10*D10*(1+$B$1) in rows 10 to 13",
    ]);
    expect(lines.findIndex((l) => l.includes("formula changes"))).toBeLessThan(lines.findIndex((l) => l.startsWith("4 |")));
  });

  it("does so where the blocks follow with no empty row between", async () => {
    const lines = await opened(towpath([...FOUR("plain"), 4, ...FOUR("raised"), 9]));
    expect(lines).toContain("F4:F7: =B4*D4");
    expect(lines).toContain("F9:F12: =B9*D9*(1+$B$1)");
    expect(lines).toContain("9 | Capstan 9 | 9 | 8 | 30 | 40 | → 324 | → 384 | → 708");
    expect(changes(lines)).toEqual([
      "# the formula changes down columns F and G, in F: =B4*D4 in rows 4 to 7, =B9*D9*(1+$B$1) in rows 9 to 12",
    ]);
  });

  it("names one row out of step in the same form", async () => {
    const lines = await opened(towpath([...FOUR("plain"), "plain", "raised", "plain", "plain", "plain"]));
    expect(changes(lines)).toEqual([
      "# the formula changes down columns F and G, in F: =B4*D4 in rows 4 to 8 and 10 to 12, =B9*D9*(1+$B$1) in row 9",
    ]);
  });

  it("has no such line where the blocks hold one formula, whatever their subtotals", async () => {
    const lines = await opened(towpath([...FOUR("plain"), 4, "empty", "plain", "plain", "plain", 10]));
    expect(lines).toContain("F10:F12: =B10*D10 → 300 | 330 | 360");
    expect(changes(lines)).toEqual([]);
  });

  it("is no edit: a file from before a save that moved the rows writes only what it changes", async () => {
    const file = towpath([...FOUR("plain"), 4, ...FOUR("raised"), 9]);
    const before = await opened(file);
    const kept = before.map((l) => (l.startsWith("# the formula changes") ? l.replace("rows 9 to 12", "rows 9 to 11") : l));
    const range = "F9:F12: =B9*D9*(1+$B$1)";
    writeFileSync(sheetOf(file), `${kept.map((l) => (l === range ? "F9:F12: =B9*D9*(1+$B$1)+5" : l)).join("\n")}\n`);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(saved.text).toContain("1 change written");
    const after = readFileSync(sheetOf(file), "utf8");
    expect(after).toContain("\nF4:F7: =B4*D4\n");
    expect(after).toContain("\nF9:F12: =B9*D9*(1+$B$1)+5\n");
  });
});
