// A save's receipt tells the same thing of many cells side by side once, with their range: formulas typed row by row
// that go on with the row above, however many columns, one formula along a row, one word down a column; each line then
// names only what differs in it. It named every cell, 46 lines of eight for a table filled row by row.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const ROWS = Array.from({ length: 20 }, (_, i) => i + 2);
const sheetOf = (file: string): string => join(`${file}.ao`, "sheets", "Sheet1.md");

/** A new workbook of twenty rowers' weeks and rate in A1:C21, its columns D to G headed and empty but for `more`. */
async function rowers(more: readonly string[] = []): Promise<string> {
  const file = written("Rowers.xlsx", new Uint8Array());
  rmSync(file);
  await runAo(["new", file], NO_RENDERER);
  const lines = ["Rower", "Weeks", "Rate", "Owed", "Fee", "Due", "Say"].map((h, i) => `${"ABCDEFG"[i]}1: ${h}`);
  for (const r of ROWS) lines.push(`A${r}: Rower ${r}`, `B${r}: ${r}`, `C${r}: 4.5`);
  writeFileSync(sheetOf(file), `${[...lines, ...more].join("\n")}\n`);
  await runAo(["save", file], NO_RENDERER);
  return file;
}

/** The receipt of a save after `cells` went on the end of each row's line, whose exit is `exit`. */
async function savedWith(file: string, cells: (row: number) => string, exit = 0): Promise<string> {
  const was = readFileSync(sheetOf(file), "utf8");
  const now = was.replace(/^(\d+) \| (Rower \d+) \| (\d+) \| ([\d.]+).*$/gmu, (_, r: string, a, b, c) =>
    `${r} | ${a} | ${b} | ${c}${cells(Number(r))}`,
  );
  expect(now).not.toBe(was);
  writeFileSync(sheetOf(file), now);
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit, saved.text).toBe(exit);
  return saved.text;
}
const owed = (r: number): string => ` | =B${r}*C${r} | =ROUND(D${r}*0.1,2) | =D${r}+E${r}`;

describe("what a save's receipt says of many cells alike", () => {
  it("names formulas that go on with the row above once, by their range", async () => {
    const text = await savedWith(await rowers(), (r) => owed(r) + (r === 7 || r === 12 ? ` | late ${r}` : ""));
    expect(text).toMatch(/line \d+: D2 \(empty\) → =B2\*C2, .*; E2 \(empty\) → =ROUND\(D2\*0\.1,2\).*; F2 \(empty\) → =D2\+E2/u);
    expect(text).toMatch(/lines \d+ to \d+: D3:F21 \(empty\) → the formulas of D2:F2, carried down$/mu);
    expect(text).toMatch(/line \d+: G7 \(empty\) → late 7$/mu);
    expect(text).toMatch(/line \d+: G12 \(empty\) → late 12$/mu);
    expect(text.match(/carried down/gu)).toHaveLength(1);
  });

  it("names the cells of the range that held something, with what", async () => {
    const text = await savedWith(await rowers(["D5: 20", "D6: 30", "E9: 2"]), owed);
    expect(text).toMatch(/D3:F21 \(empty but D5 20, D6 30, E9 2\) → the formulas of D2:F2, carried down$/mu);
  });

  it("names one word down a column once, and one formula along a row", async () => {
    const file = await rowers();
    const text = await savedWith(file, (r) => ` | ${r < 12 ? "paid" : `by ${r}`}`);
    expect(text).toMatch(/lines \d+ to \d+: D2:D11 \(empty\) → paid$/mu);
    expect(text).toMatch(/line \d+: D12 \(empty\) → by 12$/mu);
    writeFileSync(sheetOf(file), `${readFileSync(sheetOf(file), "utf8").trimEnd()}\nB23: =SUM(B2:B21)\nC23: =SUM(C2:C21)\nD23: =SUM(D2:D21)\n`);
    const totals = (await runAo(["save", file], NO_RENDERER)).text;
    expect(totals).toMatch(/lines \d+ to \d+: B23:D23 \(empty\) → =SUM\(B2:B21\), and so on to the right/mu);
    expect(totals).not.toContain("SUM(C2");
  });
});

describe("what a save's receipt says of many lines not written", () => {
  it("names the first of those one reason keeps back, and counts the rest by their lines", async () => {
    const file = await rowers();
    const text = await savedWith(file, (r) => (r === 2 ? owed(r) : ` | =B${r}*C${r} | 1 | 2 | 3 | 4 | 5`), 1);
    expect(text).toMatch(/^Saved Rowers\.xlsx: 3 changes written, 19 not\./u);
    expect(text).toMatch(/line 5: 3 \| Rower 3 \| 3 \| .*: it has 9 cells, and the block A1:G21/u);
    expect(text).toMatch(/lines 6 to 23 \(18\): not written for the same reason, each in its own cells\.$/mu);
    expect(text.match(/it has 9 cells/gu)).toHaveLength(1);
  });

  it("counts so the cells one unknown function is typed in, and names another reason whole", async () => {
    const text = await savedWith(await rowers(), (r) => ` | ${r === 9 ? "=SUM(Bows[Weeks])" : `=SUMM(B${r}:C${r})`}`, 1);
    expect(text).toMatch(/line 4: D2 \(empty\) → =SUMM\(B2:C2\): not written, since Excel has no function SUMM/u);
    expect(text).toMatch(/lines 5 to 10, 12 to 23 \(18\): not written for the same reason, each in its own cells\.$/mu);
    expect(text).toMatch(/line 11: D9 \(empty\) → =SUM\(Bows\[Weeks\]\): not written, since the workbook has no table/u);
  });
});
