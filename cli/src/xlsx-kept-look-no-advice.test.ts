// A total's bold given in one save, its figures written in the next: the second save's receipt neither names the total
// unlike its column nor gives a line that takes the bold off, as the cells keep the look they had. New rows that took a
// total's bold are named still, each run of rows with a line of its own, never one line over the total between them.
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";

const NO_RENDERER = { PATH: "" };
const dirs: string[] = [];
afterEach(() => {
  for (const d of dirs.splice(0)) rmSync(d, { recursive: true, force: true });
});

/** Three stores of eight crates each in rows 2 to 28, a total under each, in rows 10, 19 and 28. */
const TOTALS = [10, 19, 28];
const ROWS = Array.from({ length: 27 }, (_, k) => k + 2);
const LOOKS = [
  "A1:B1: bold",
  "B2:B28: number #,##0",
  ...TOTALS.flatMap((r) => [`A${r}: bold`, `B${r}: number #,##0 · bold`]),
];
const label = (row: number): string => (TOTALS.includes(row) ? `Total by row ${row}` : `Crate ${row}`);
const count = (row: number): string => (TOTALS.includes(row) ? `=SUM(B${row - 8}:B${row - 1})` : String(row * 7));

/** Sheet1 of a new workbook, `cells` and `looks` written in one save: its file. */
async function made(cells: readonly string[], looks: readonly string[]): Promise<string> {
  const dir = mkdtempSync(join(tmpdir(), "ao-test-"));
  dirs.push(dir);
  const file = join(dir, "Gear.xlsx");
  await runAo(["new", file], NO_RENDERER);
  writeFileSync(join(`${file}.ao`, "sheets", "Sheet1.md"), `${cells.join("\n")}\n`);
  const format = join(`${file}.ao`, "format.md");
  writeFileSync(format, `${readFileSync(format, "utf8")}\n## Sheet1\n${looks.join("\n")}\n`);
  await save(file);
  return file;
}

async function save(file: string): Promise<string> {
  const said = await runAo(["save", file], NO_RENDERER);
  expect({ exit: said.exit, text: said.text }).toMatchObject({ exit: 0 });
  return said.text;
}

function edit(file: string, path: string, change: (text: string) => string): void {
  const at = join(`${file}.ao`, path);
  const was = readFileSync(at, "utf8");
  const now = change(was);
  expect(now).not.toBe(was);
  writeFileSync(at, now);
}

const advice = (text: string): string[] =>
  [...text.matchAll(/`([A-Z]+\d+(?::[A-Z]+\d+)?): like [A-Z]+\d+`/gu)].map((m) => m[1] ?? "");
const LABELS = ["A1: Crate", "B1: Count", ...ROWS.map((r) => `A${r}: ${label(r)}`)];
const COUNTS = ROWS.map((r) => `B${r}: ${count(r)}`);

describe("the receipt's cells unlike the rest of their column", () => {
  it("are no totals whose bold an earlier save gave, when their figures are written", async () => {
    const file = await made(LABELS, LOOKS);
    edit(file, "sheets/Sheet1.md", (t) => `${t.trimEnd()}\n${COUNTS.join("\n")}\n`);
    const text = await save(file);
    expect(advice(text)).toEqual([]);
    expect(text).not.toContain("unlike the rest");
    expect(readFileSync(join(`${file}.ao`, "format.md"), "utf8")).toMatch(/^B28: .*bold/mu);
  });

  it("are the rows put in under two totals, whose bold they took, each on a line of its own", async () => {
    const file = await made([...LABELS, ...COUNTS], LOOKS);
    const under = (row: number, piece: string) => (t: string) =>
      t.replace(new RegExp(`^${row} \\| .*$`, "mu"), (line) => `${line}\n+ | ${piece} | 9`);
    edit(file, "sheets/Sheet1.md", under(10, "Crate 10a"));
    edit(file, "sheets/Sheet1.md", under(19, "Crate 19a"));
    const text = await save(file);
    expect(advice(text)).toEqual(["A11", "A21", "B11", "B21"]);
  });
});
