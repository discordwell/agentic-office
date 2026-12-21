// A row line with more cells than its block has columns is refused whole, with its count, the block's columns and what
// to write where a new column is meant. One empty cell too many put every cell after it a column off and the last in a
// column the block does not have, and the save said only which cells of the row stayed empty.
import { appendFileSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "./xlsx/layout.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const KILOS = [12.5, 8, 14.25];

/** Each hive and what each gave, a heading and three rows in B2:E5, opened; `last` gives column E's cells by row. */
async function opened(
  last: (row: number) => { readonly v: number; readonly f?: string } = (r) => ({ v: KILOS[r - 3] ?? 0 }),
): Promise<{ readonly file: string; readonly sheet: string }> {
  const s = new XSheet("Skeps");
  s.line(2, 2, [{ v: "Hive" }, { v: "Minder" }, { v: "Supers" }, { v: "Kilos" }]);
  s.line(3, 2, [{ v: "H1" }, { v: "Odo" }, { v: 9 }, last(3)]);
  s.line(4, 2, [{ v: "H2" }, { v: "Odo" }, { v: 7 }, last(4)]);
  s.line(5, 2, [{ v: "H3" }, { v: "Bex" }, { v: 10 }, last(5)]);
  const file = bookFile("Skeps.xlsx", [s]);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  return { file, sheet: join(`${file}.ao`, "sheets/Skeps.md") };
}

/** Each filled cell of the rows from `from` on: "B6 H4". */
function filled(file: string, from: number): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const cells = m.model.sheets[0]?.cells;
  return (cells?.rowNumbers() ?? [])
    .filter((r) => r >= from)
    .flatMap((r) => cells?.row(r) ?? [])
    .flatMap(({ at, cached: v }) =>
      v?.kind === "text" || v?.kind === "number"
        ? [`${String.fromCharCode(64 + at.col)}${at.row} ${v.kind === "text" ? v.s : v.n}`]
        : [],
    );
}

describe("a row line with one cell more than its block's columns", () => {
  it.each([
    ["a line of the next row", "6 | H4 |  | Bex | 8 | 11", /line \d+: 6 \| H4 .*it has 5 cells, .*B2:E5.* has 4 columns, B to E/u],
    ["a `+ |` line", "+ | H4 |  | Bex | 8 | 11", /line \d+: \+ \| H4 .*it has 5 cells, .*B2:E5.* has 4 columns, B to E/u],
  ])("is refused with both counts, and writes no cell: %s", async (_, line, says) => {
    const { file, sheet } = await opened();
    appendFileSync(sheet, `${line}\n`);
    const { text, exit } = await runAo(["save", file], NO_RENDERER);
    expect(filled(file, 6)).toEqual([]);
    expect(exit).not.toBe(0);
    expect(text).toMatch(says);
    expect(text).toMatch(/a new column F is meant, give it a heading on row 2's line/u);
  });

  it("is refused where its last cell is the formula of the block's last column", async () => {
    const { file, sheet } = await opened((r) => ({ f: `D${r}*2`, v: r }));
    appendFileSync(sheet, "6 | H4 |  | Bex | 8 | =D6*2\n");
    const { text } = await runAo(["save", file], NO_RENDERER);
    expect(filled(file, 6)).toEqual([]);
    expect(text).toMatch(/it has 5 cells/u);
  });

  it("is refused on a row the block has, whose cells stay as they were", async () => {
    const { file, sheet } = await opened();
    writeFileSync(sheet, readFileSync(sheet, "utf8").replace("H2 | Odo", "H2 |  | Odo"));
    const { text } = await runAo(["save", file], NO_RENDERER);
    expect(filled(file, 4)).toEqual(["B4 H2", "C4 Odo", "D4 7", "E4 8", "B5 H3", "C5 Bex", "D5 10", "E5 14.25"]);
    expect(text).toMatch(/it has 5 cells.*or write its cell on a line of its own, `F4: 8`/u);
  });
});

describe("a row line its block has room for", () => {
  it("is written with a new column where the heading line has the column's heading", async () => {
    const { file, sheet } = await opened();
    const text = readFileSync(sheet, "utf8").replace("Supers | Kilos", "Supers | Kilos | Note");
    writeFileSync(sheet, `${text}6 | H4 | Bex | 8 | 11 | weak queen\n`);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit, saved.text).toBe(0);
    expect(filled(file, 6)).toEqual(["B6 H4", "C6 Bex", "D6 8", "E6 11", "F6 weak queen"]);
  });

  it("is written with formulas put beside the block, whose last column holds none", async () => {
    const { file, sheet } = await opened();
    appendFileSync(sheet, "6 | H4 | Bex | 8 | 11 | =D6+E6\n");
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(filled(file, 6), saved.text).toEqual(["B6 H4", "C6 Bex", "D6 8", "E6 11", "F6 19"]);
  });

  it("is written where only empty cells stand past the block's last column", async () => {
    const { file, sheet } = await opened();
    appendFileSync(sheet, "6 | H4 | Bex | 8 | 11 |  |\n");
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit, saved.text).toBe(0);
    expect(filled(file, 6)).toEqual(["B6 H4", "C6 Bex", "D6 8", "E6 11"]);
  });

  it("is written as a new table's where rows stand empty between it and the block, whatever heads them", async () => {
    const { file, sheet } = await opened();
    appendFileSync(sheet, "\n9 | Hive | Minder | May | June | July\n10 | H1 | Odo | 3 | 4 | 5\n");
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit, saved.text).toBe(0);
    expect(filled(file, 6)).toHaveLength(10);
  });

  it.each([
    ["right under it", 6],
    ["with empty rows between", 9],
  ])("is written as a second table under the first, wider than it, where a heading of its own names its rows: %s", async (_, at) => {
    const { file, sheet } = await opened();
    const second = [`## B${at}:F${at + 1}: a row a line`, `${at} | Hive | Minder | Supers | Kilos | Queen`, `${at + 1} | H1 | Odo | 9 | 11 | marked`];
    appendFileSync(sheet, `${second.join("\n")}\n`);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit, saved.text).toBe(0);
    expect(filled(file, 6)).toEqual([
      ...["B", "C", "D", "E", "F"].map((c, k) => `${c}${at} ${["Hive", "Minder", "Supers", "Kilos", "Queen"][k]}`),
      ...["B", "C", "D", "E", "F"].map((c, k) => `${c}${at + 1} ${["H1", "Odo", "9", "11", "marked"][k]}`),
    ]);
  });
});
