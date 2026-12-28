// A formula that names a table's column with a mark in its heading, Order #, Cost [EUR], Guide's share, writes a ' before
// the mark: Tours[Order '#]. Its value is worked out and stored like any other's, now and when a figure changes, also
// where the heading breaks into two lines or a name of the workbook reads it.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Table Tours in A1:D3, headed Order #, Cost [EUR], Guide's share and Walkers over two lines; Sums is empty. */
function tours(): string {
  const heads = ["Order #", "Cost [EUR]", "Guide's share", "Walkers\non the day"];
  const s = new XSheet("Tours");
  s.line(1, 1, heads.map((v) => ({ v })));
  s.line(2, 1, [{ v: 31 }, { v: 40 }, { v: 4 }, { v: 9 }]);
  s.line(3, 1, [{ v: 32 }, { v: 65 }, { v: 6 }, { v: 12 }]);
  const columns = heads.map((name) => ({ name: name.replace("\n", "_x000a_") }));
  s.tables.push({ name: "Tours", ref: "A1:D3", totals: false, columns });
  const sums = new XSheet("Sums");
  sums.put(1, 2, { f: "SUM(Tours[Walkers\non the day])" });
  const names = [{ name: "Costs", formula: "Tours[Cost '[EUR']]" }];
  return written("Tours.xlsx", writeXlsx({ title: "Tours", sheets: [s, sums], names, date1904: false }));
}

const values = (file: string, col: number, rows: readonly number[]): (number | string)[] => {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  return rows.map((row) => {
    const c = m.model.sheets[1]?.cells.get(row, col)?.cached;
    return c?.kind === "number" ? c.n : "none";
  });
};

async function saved(file: string, path: string, edit: (text: string) => string): Promise<string> {
  const at = join(`${file}.ao`, path);
  writeFileSync(at, edit(readFileSync(at, "utf8")));
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit, r.text).toBe(0);
  return r.text;
}

describe("a formula that names a column with a mark in its heading", () => {
  it("is worked out, and again when a figure of the column changes", async () => {
    const file = tours();
    await runAo(["open", file], NO_RENDERER);
    const formulas = ["=MAX(Tours[Order '#])", "=SUM(Tours[Cost '[EUR']])", "=SUM(Tours[[Cost '[EUR']]:[Guide''s share]])", "=SUM(Costs)"];
    await saved(file, "sheets/Sums.md", (t) => `${t.trimEnd()}\n${formulas.map((f, k) => `A${k + 1}: ${f}`).join("\n")}\n`);
    expect(values(file, 1, [1, 2, 3, 4])).toEqual([32, 105, 115, 105]);
    const text = await saved(file, "sheets/Tours.md", (t) => t.replace("| 65 |", "| 75 |").replace("| 12", "| 14").replace(/^B3: 65$/mu, "B3: 75").replace(/^D3: 12$/mu, "D3: 14"));
    expect(text).not.toContain("left for Excel");
    expect(values(file, 1, [1, 2, 3, 4])).toEqual([32, 115, 125, 115]);
    expect(values(file, 2, [1])).toEqual([23]);
  });
});
