// A row a save writes into a table fills each column every other data row of that table fills, so the row multiplies
// out on its face: where it leaves such a cell empty, the receipt names the cell, before the work is called done. A
// column the other rows leave empty in places, the header and the totals are not held to it.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/**
 * Sheet "Grains": Grain, Sacks, Rate and Cost (Sacks × Rate) on rows 2 to 5, a Note on row 3 only, and a total row 6
 * that sums Sacks and Cost and leaves Rate empty.
 */
function grains(): XSheet {
  const s = new XSheet("Grains");
  s.line(1, 1, [{ v: "Grain" }, { v: "Sacks" }, { v: "Rate" }, { v: "Cost" }, { v: "Note" }]);
  const rows: [string, number, number][] = [
    ["Oats", 12, 4.5],
    ["Barley", 9, 5.25],
    ["Rye", 15, 3.75],
    ["Spelt", 7, 6.1],
  ];
  rows.forEach(([grain, sacks, rate], i) => {
    const r = i + 2;
    s.line(r, 1, [
      { v: grain },
      { v: sacks },
      { v: rate },
      { f: `B${r}*C${r}`, v: sacks * rate },
      ...(r === 3 ? [{ v: "damp" }] : []),
    ]);
  });
  s.line(6, 1, [
    { v: "Total" },
    { f: "SUM(B2:B5)", v: 43 },
    null,
    { f: "SUM(D2:D5)", v: rows.reduce((n, [, a, b]) => n + a * b, 0) },
  ]);
  return s;
}

it("names a row the save wrote that leaves empty a cell every other data row of its table fills", async () => {
  const file = bookFile("Grains.xlsx", [grains()]);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const path = join(`${file}.ao`, "sheets", "Grains.md");
  const text = readFileSync(path, "utf8");
  expect(text).toMatch(/^3 \| Barley \|/mu);
  // Two rows after Barley: Sorghum fills every column the others fill; Millet leaves its Rate empty.
  writeFileSync(
    path,
    text.replace(/^(3 \| Barley \|.*)$/mu, "$1\n+ | Sorghum | 10 | 4\n+ | Millet | 8"),
  );
  const saved = await runAo(["save", file], NO_RENDERER);
  const lines = saved.text.split("\n").filter((l) => l.includes("which this save wrote, leaves"));
  expect({
    exit: saved.exit,
    millet: lines.some((l) => /Grains row 5\b.*\bC5 \("Rate"\)/u.test(l)),
    sorghum: lines.some((l) => /\bC4\b|row 4\b/u.test(l)),
    note: lines.some((l) => /\bE5\b/u.test(l)),
  }).toEqual({ exit: 0, millet: true, sorghum: false, note: false });
});

it("says of two rows that leave the same cell empty only what is true: which rows fill it", async () => {
  const file = bookFile("Grains.xlsx", [grains()]);
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "sheets", "Grains.md");
  writeFileSync(
    path,
    readFileSync(path, "utf8").replace(/^(3 \| Barley \|.*)$/mu, "$1\n+ | Sorghum | 10\n+ | Millet | 8"),
  );
  const saved = await runAo(["save", file], NO_RENDERER);
  const lines = saved.text.split("\n").filter((l) => l.includes("which this save wrote, leaves"));
  expect(lines.map((l) => /leaves (\S+) .* where (every .* row.*) of/u.exec(l)?.slice(1))).toEqual([
    ["C4", "every data row this save did not write"],
    ["C5", "every data row this save did not write"],
  ]);
});
