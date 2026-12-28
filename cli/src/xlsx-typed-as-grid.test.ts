// A new sheet typed as a person types a grid: a line of column letters over the rows, Markdown's rule and bars, and the
// looks in the sheet's own file, their words joined by commas or `and`. The letters are no cells, a look goes to its
// cells, and what one line gives a cell no later line's words replace.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** The sheet file typed at its end and saved: what the save said, its exit, the cells and the looks laid out. */
async function typed(file: string, text: string): Promise<{ readonly text: string; readonly exit: number; readonly cells: Record<string, string>; readonly looks: string[] }> {
  const sheet = join(`${file}.ao`, "sheets", "Sheet1.md");
  writeFileSync(sheet, `${readFileSync(sheet, "utf8").trimEnd()}\n${text}\n`);
  const saved = await runAo(["save", file], NO_RENDERER);
  const read = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof read === "string") throw new Error(read);
  const cells = read.model.sheets[0]?.cells;
  const all = (cells?.rowNumbers() ?? []).flatMap((r) => [...(cells?.row(r) ?? [])]);
  const said = all.map((c) => [`${String.fromCharCode(64 + c.at.col)}${c.at.row}`, c.formula !== null ? `=${c.formula.stored}` : c.cached === null ? "" : "s" in c.cached ? c.cached.s : "n" in c.cached ? String(c.cached.n) : ""]);
  const looks = readFileSync(join(`${file}.ao`, "format.md"), "utf8").split("\n").filter((l) => /^[A-Z]+\d+(?::[A-Z]+\d+)?: /u.test(l));
  return { text: saved.text, exit: saved.exit, cells: Object.fromEntries(said.filter(([, v]) => v !== "")), looks };
}
async function empty(): Promise<string> {
  const file = join(written("seed.txt", new Uint8Array()), "..", "Mill.xlsx");
  await runAo(["new", file], NO_RENDERER);
  return file;
}

const MILL = { A1: "Hopper", B1: "Grist", A2: "Flume", B2: "40", A3: "Total", B3: "=SUM(B2:B2)" };

describe("a new sheet typed as a grid", () => {
  it.each([
    ["the letters over numbered rows", "  | A | B\n1 | Hopper | Grist\n2 | Flume | 40\n3 | Total | =SUM(B2:B2)\nA3:B3: bold · top border"],
    ["Markdown's table with a corner", "| | A | B |\n|---|---|---|\n| 1 | Hopper | Grist |\n| 2 | Flume | 40 |\n| 3 | Total | =SUM(B2:B2) |\nA3:B3: bold, top border"],
    ["rows without a number", "| A | B |\n|---|---|\n| Hopper | Grist |\n| Flume | 40 |\n| Total | =SUM(B2:B2) |\nA3:B3: top border and bold"],
    ["the look before the rows", "A3:B3: bold · top border\n1 | Hopper | Grist\n2 | Flume | 40\n3 | Total | =SUM(B2:B2)"],
  ])("writes no letter and no look as a cell: %s", async (_, text) => {
    const saved = await typed(await empty(), text);
    expect(saved.exit, saved.text).toBe(0);
    expect(saved.cells).toEqual(MILL);
    expect(saved.looks.find((l) => l.startsWith("A3:B3: "))).toMatch(/bold.*top border|top border.*bold/u);
  });

  it("reads the letters over rows typed under a list that stands, and leaves a comparison of A and B as it is", async () => {
    const file = await empty();
    await typed(file, "1 | Hopper | Grist\n2 | Flume | 40\n3 | Total | =SUM(B2:B2)");
    const more = await typed(file, "| # | A | B |\n| 5 | Leat | 7 |\nB5: #,##0.00");
    expect(more.exit, more.text).toBe(0);
    expect(more.cells).toEqual({ ...MILL, A5: "Leat", B5: "7" });
    expect((await typed(await empty(), "| | A | B |\n|---|---|---|\n| Grist | 40 | 50 |")).cells).toEqual({ B1: "A", C1: "B", A2: "Grist", B2: "40", C2: "50" });
  });

  it("keeps a formula and a figure where a later line gives the cell words, and names that line", async () => {
    const saved = await typed(await empty(), "1 | Hopper | Grist\n2 | Flume | 40\n3 | Total | =SUM(B2:B2)\nA3:B3: ask the miller\nB2: to be weighed");
    expect(saved.exit).toBe(1);
    expect(saved.cells).toEqual(MILL);
    expect(saved.text).toContain("A3:B3: ask the miller");
    expect(saved.text).toContain("B2: to be weighed");
  });
});
