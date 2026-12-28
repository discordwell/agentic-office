// A sheet renamed in book.md and written in the same save under its new file name, its old file removed, is that
// sheet: its cells are written from the new file, read against the old file's lines, and a format.md section under
// the new name sets its looks. Each result is read from the saved file.
import { existsSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Fronds 2031": a frond count a bed, under a header. */
function fronds(): XSheet {
  const s = new XSheet("Fronds 2031");
  s.line(1, 1, [{ v: "Plot" }, { v: "Fronds" }]);
  [
    ["north", 14],
    ["shade", 9],
    ["wall", 22],
  ].forEach(([plot, n], k) => s.line(k + 2, 1, [{ v: plot ?? "" }, { v: n ?? 0 }]));
  return s;
}

/** The sheet again under its new name: a year first, and a second year's counts. */
const REWRITTEN = [
  "A1: Year",
  "B1: Plot",
  "C1: Fronds",
  ...["north", "shade", "wall"].flatMap((plot, k) => [
    `A${k + 2}: '2031`,
    `B${k + 2}: ${plot}`,
    `C${k + 2}: ${[14, 9, 22][k] ?? 0}`,
    `A${k + 5}: '2032`,
    `B${k + 5}: ${plot}`,
    `C${k + 5}: ${[16, 11, 25][k] ?? 0}`,
  ]),
  "",
].join("\n");

/** The saved workbook's sheet names, and its first sheet's columns A to C top down and column A's width. */
function savedBook(file: string): { names: string[]; cells: string[]; width: number | undefined } {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  const cells: string[] = [];
  for (const row of s?.cells.rowNumbers() ?? [])
    for (const col of [1, 2, 3]) {
      const v = s?.cells.get(row, col)?.cached;
      cells.push(v?.kind === "text" ? v.s : v?.kind === "number" ? String(v.n) : "");
    }
  return { names: m.model.sheets.map((x) => x.name), cells, width: s?.cols.get(1)?.size ?? undefined };
}

describe("a sheet renamed in book.md and written under its new file name", () => {
  it("is renamed and written from the new file, its format.md section under the new name too", async () => {
    const file = bookFile("Fernery.xlsx", [fronds()]);
    await runAo(["open", file], NO_RENDERER);
    const dir = `${file}.ao`;
    const book = join(dir, "book.md");
    writeFileSync(book, readFileSync(book, "utf8").replace(/^1\. Fronds 2031\b/mu, "1. Fronds"));
    rmSync(join(dir, "sheets", "Fronds 2031.md"));
    writeFileSync(join(dir, "sheets", "Fronds.md"), REWRITTEN);
    const format = join(dir, "format.md");
    const had = existsSync(format) ? readFileSync(format, "utf8") : "";
    writeFileSync(format, `${had.replace(/\n## Fronds 2031\n[^#]*/u, "\n")}\n## Fronds\nwidths: A 14\n`);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.text).not.toMatch(/no sheet|Not written|file was removed/u);
    expect(saved.exit).toBe(0);
    const got = savedBook(file);
    expect(got.names).toEqual(["Fronds"]);
    expect(got.cells).toEqual([
      ...["Year", "Plot", "Fronds"],
      ...["2031", "north", "14"],
      ...["2031", "shade", "9"],
      ...["2031", "wall", "22"],
      ...["2032", "north", "16"],
      ...["2032", "shade", "11"],
      ...["2032", "wall", "25"],
    ]);
    expect(got.width).toBeCloseTo(14, 0);
  });
});
