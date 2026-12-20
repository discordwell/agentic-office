// The rows a save makes taller so their wrapped text shows whole are summed up in the receipt as its cell changes are,
// where every set of rows of one height had a line of its own: 40 rows of wrapped text took about 40 lines.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Silting notes of each length in turn, so neighbouring rows wrap to different heights. */
const WORDS = [4, 12, 24, 40];

/** Sheet "Leats": a header row, then `rows` leats whose silting notes run long in rows `long`. */
function leats(rows: number, long: (r: number) => boolean): XSheet {
  const s = new XSheet("Leats");
  s.line(1, 1, [{ v: "Leat" }, { v: "Silting" }]);
  for (let r = 2; r <= rows + 1; r++) {
    const n = long(r) ? (WORDS[r % WORDS.length] ?? 4) : 1;
    const silting = Array.from({ length: n }, () => "reed and silt").join(" ");
    s.line(r, 1, [{ v: `L${r}` }, { v: silting }]);
  }
  return s;
}

/** The receipt of a save that wraps column B of Leats, 20 characters wide. */
async function wrapped(sheet: XSheet, rows: number): Promise<string> {
  const file = bookFile("Leats.xlsx", [sheet]);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const format = join(`${file}.ao`, "format.md");
  const text = readFileSync(format, "utf8");
  expect(text).toMatch(/^## Leats$/mu);
  writeFileSync(format, `${text.trimEnd()}\nwidths: A 8 · B 20\nB2:B${rows + 1}: wrap\n`);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(0);
  return r.text;
}

const heightLines = (text: string): string[] =>
  text.split("\n").filter((l) => / pt tall, so their wrapped text shows whole$/u.test(l));

describe("rows a save makes taller", () => {
  it("are one line for the sheet, with the heights' spread, where they are many", async () => {
    const text = await wrapped(leats(40, () => true), 40);
    expect(heightLines(text)).toEqual([
      expect.stringMatching(/^- Leats rows 2 to 41 made \d+ to \d+ pt tall, so /u),
    ]);
  });

  it("are a line a height, their rows in runs, where they are few", async () => {
    const text = await wrapped(leats(8, (r) => r === 3 || r === 4 || r === 7), 8);
    const lines = heightLines(text);
    expect(lines.length).toBeGreaterThan(0);
    expect(lines.length).toBeLessThanOrEqual(3);
    for (const l of lines)
      expect(l).toMatch(/^- Leats rows? (?:\d+(?: to \d+)?(?:, )?)+ made \d+ pt/u);
    expect(lines.join("\n")).not.toMatch(/rows \d+ made/u);
  });
});
