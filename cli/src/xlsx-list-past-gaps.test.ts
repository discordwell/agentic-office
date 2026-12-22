// A list kept in parts with empty rows between them, months of a log each under its own band, reads a row a line all the
// way down in its sheet's file, where two empty rows turned all that followed into a cell a line. What stands under a
// list and is not of it, a signature, a summary or another table, is not taken into it.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
type Value = string | number | null;

/** A workbook of sheet "Loans": a title, a header in row 3 and `parts` from row 4, each set of rows after its gap. */
async function opened(parts: readonly { readonly gap: number; readonly rows: readonly (readonly Value[])[] }[]): Promise<{
  readonly file: string;
  readonly path: string;
}> {
  const s = new XSheet("Loans");
  s.line(1, 1, [{ v: "Tool loans" }]);
  s.line(3, 1, ["Item", "Member", "Days", "Fee"].map((v) => ({ v })));
  let row = 4;
  for (const { gap, rows } of parts) {
    row += gap;
    for (const cells of rows) s.line(row++, 1, cells.map((v) => (v === null ? null : { v })));
  }
  const file = bookFile("Loans.xlsx", [s]);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  return { file, path: join(`${file}.ao`, "sheets/Loans.md") };
}

const loans = (n: number, from = 1): Value[][] =>
  Array.from({ length: n }, (_, k) => [`Drill ${from + k}`, `M${100 + from + k}`, 3 + k, 7.5 + k]);
/** The headings of the sheet's blocks: "A3:D9". */
const blocks = (path: string): string[] =>
  [...readFileSync(path, "utf8").matchAll(/^## ([A-Z]+\d+:[A-Z]+\d+): a row a line/gmu)].map((m) => m[1] ?? "");

describe("a list with empty rows between its parts", () => {
  it("reads a row a line down to its last total", async () => {
    const { path } = await opened([
      { gap: 0, rows: [["MAY"], ...loans(5), [null, "May total", 25]] },
      { gap: 2, rows: [["JUNE"], ...loans(4, 6), [null, "June total", 18]] },
      { gap: 3, rows: [["JULY"], ...loans(3, 10), [null, "July total", 12]] },
    ]);
    expect(blocks(path)).toEqual(["A3:D26"]);
    expect(readFileSync(path, "utf8")).toMatch(/^25 \| Drill 12 \| M112 \| 5 \| 9\.5$/mu);
  });

  it("takes a change and a new row in a later part", async () => {
    const { file, path } = await opened([{ gap: 0, rows: loans(5) }, { gap: 2, rows: loans(4, 6) }]);
    const text = readFileSync(path, "utf8").replace(/^12 \| .*$/mu, "12 | Drill 7 | M107 | 9 | 8.5\n+ | Saw 1 | M120 | 2 | 6");
    writeFileSync(path, text);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit, saved.text).toBe(0);
    expect(readFileSync(path, "utf8")).toMatch(/^12 \| Drill 7 \| M107 \| 9 \| 8\.5\n13 \| Saw 1 \| M120 \| 2 \| 6\n14 \| Drill 8 /mu);
  });
});

describe("what stands under a list", () => {
  it.each([
    ["a signature and a note", [["Checked by", "Desk 2"], ["Date", "4 May"], ["Fees are per day."]]],
    ["a summary of two columns", [["Drills", null, null, 6], ["Saws", null, null, 0], ["Sanders", null, null, 2]]],
    ["values of other kinds in its columns", [[1, 2, "ok", "fine"], [3, 4, "ok", "late"], [5, 6, "ok", "fine"]]],
  ] as const)("stays out of it: %s", async (_, under) => {
    const { path } = await opened([{ gap: 0, rows: loans(6) }, { gap: 2, rows: under }]);
    expect(blocks(path)[0]).toBe("A3:D9");
  });

  it("is a block of its own where it has a header", async () => {
    const { path } = await opened([
      { gap: 0, rows: loans(6) },
      { gap: 2, rows: [["Tool", "Bay", "Count", "Price"], ...loans(4, 20)] },
    ]);
    expect(blocks(path)).toEqual(["A3:D9", "A12:D16"]);
  });
});
