// An untagged PDF's table drawn with no rules, its figures set right (testing/from-pdf/ledger.pdf, its lines in
// ledger.txt): a row whose label wraps to a second line, its figures centred beside the two lines, and a row whose
// figures stand closer than a word's width apart are rows of the page's one table, as the total row is, so pages/NN.md
// prints the table on one line from its head row to the page's last row, and none of its words on a line of their own.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterAll, beforeAll, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { fromPdfFixture } from "./testing/from-pdf.ts";

const MS = 120_000;
let pages: string[][];

beforeAll(async () => {
  const { pdf } = fromPdfFixture("ledger.pdf");
  const opened = await runAo(["open", pdf], { PATH: "" });
  expect(opened.exit, opened.text).toBe(0);
  pages = ["01.md", "02.md"].map((p) => readFileSync(join(`${pdf}.ao`, "pages", p), "utf8").split("\n"));
}, MS);
afterAll(removeCopies);

it("prints page 1's table on one line, from its head row to the page's last row", () => {
  const [one = []] = pages;
  const table = one.filter((l) => l.includes(" | "));
  expect(table).toHaveLength(1);
  const [line = ""] = table;
  expect(line.startsWith("Item | Budget | Spent | Left · Seed and compost | 640.00 | 598.20 | 41.80")).toBe(true);
  for (const words of [
    "Pond liner by the north gate",
    "Insurance | 410.00 | 410.00 | 0.00",
    "Boundary fence, half the cost",
    "Lock and keys | 60.00 | 54.00 | 6.00",
  ])
    expect(line).toContain(words);
  expect(line.endsWith("Mower service | 115.00 | 115.00 | 0.00")).toBe(true);
  expect(one.filter((l) => /12,340\.00|stones and pump/u.test(l))).toEqual([line]);
});

it("prints page 2's table with its total row, and the total's figures on no line of their own", () => {
  const two = pages[1] ?? [];
  const table = two.filter((l) => l.includes(" | "));
  expect(table).toHaveLength(1);
  expect(table[0]).toContain("Spare canes | 24.00 | 23.10 | 0.90 · Total | 18,417.00");
  expect(table[0]?.endsWith("376.31")).toBe(true);
  expect(two.filter((l) => /18,417\.00|376\.31/u.test(l))).toEqual(table);
});
