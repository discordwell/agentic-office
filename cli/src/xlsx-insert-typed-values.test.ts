// The lines right under an `insert` line are the new rows' whatever values they carry, a value the folder shows at the
// same address in the row the insert moves down too: each is written in the new row. In a sheet laid out a cell a line,
// the folder's own line for a cell, left where it was under the new row's lines, stays that cell's, and the receipt
// says it read it so.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { copied, removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Strake": a ware a row, its spins, in C twice the spins, and the spins summed under them. */
function strake(): XSheet {
  const s = new XSheet("Strake");
  s.line(1, 1, [{ v: "Ware" }, { v: "Spins" }, { v: "Laps" }]);
  const rows: [string, number][] = [
    ["Ewer", 3],
    ["Urn", 2],
    ["Sieve", 1],
    ["Ladle", 4],
    ["Flask", 2],
  ];
  rows.forEach(([ware, n], k) => s.line(k + 2, 1, [{ v: ware }, { v: n }, { f: `B${k + 2}*2`, v: n * 2 }]));
  s.line(7, 1, [{ v: "Tally" }, { f: "SUM(B2:B6)", v: 12 }]);
  return s;
}

/** Each cell of the saved sheet that holds something: a formula as stored with its value, else its value. */
function cellsOf(file: string): Record<string, string> {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const out: Record<string, string> = {};
  const s = m.model.sheets[0];
  for (const row of s?.cells.rowNumbers() ?? [])
    for (const c of s?.cells.row(row) ?? []) {
      const v = c.cached;
      const shown = v?.kind === "number" ? String(v.n) : v?.kind === "text" ? v.s : "";
      const at = `${String.fromCharCode(64 + c.at.col)}${row}`;
      if (c.formula !== null || shown !== "") out[at] = c.formula === null ? shown : `=${c.formula.stored} → ${shown}`;
    }
  return out;
}

const sheetOf = (file: string, name: string): string => join(`${file}.ao`, "sheets", `${name}.md`);

/** The workbook opened, with `added` right under the line `after` of its sheet file. */
async function openedWith(name: string, sheet: XSheet, after: string, added: readonly string[]): Promise<string> {
  const file = bookFile(`${name}.xlsx`, [sheet]);
  await runAo(["open", file], NO_RENDERER);
  const path = sheetOf(file, sheet.name);
  const text = readFileSync(path, "utf8");
  expect(text).toContain(`\n${after}\n`);
  writeFileSync(path, text.replace(`\n${after}\n`, `\n${[after, ...added].join("\n")}\n`));
  return file;
}

/** The second save's answer, and whether a fresh copy of the saved file opens to the folder the save left. */
async function settled(file: string, sheet: string): Promise<{ again: string; same: boolean }> {
  const again = (await runAo(["save", file], NO_RENDERER)).text;
  const copy = copied(file, "fresh.xlsx");
  await runAo(["open", copy], NO_RENDERER);
  const same = readFileSync(sheetOf(copy, sheet), "utf8") === readFileSync(sheetOf(file, sheet), "utf8");
  return { again: again.split("\n")[0] ?? "", same };
}

const ROW_3 = "3 | Urn | 2 | → 4";

describe("a new row's typed value that the row the insert moves down shows at that address", () => {
  it("is written in the new row, and the sum counts it", async () => {
    const file = await openedWith("Strake1", strake(), ROW_3, ["insert 1 row after 3", "A4: Churn", "B4: 1"]);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(saved.text).toContain("B4 (new row) → 1");
    expect(cellsOf(file)).toMatchObject({
      A4: "Churn",
      B4: "1",
      C4: "=B4*2 → 2",
      A5: "Sieve",
      B5: "1",
      A6: "Ladle",
      B6: "4",
      A7: "Flask",
      B7: "2",
      A8: "Tally",
      B8: "=SUM(B2:B7) → 13",
    });
    expect(await settled(file, "Strake")).toEqual({ again: expect.stringContaining("Nothing to save"), same: true });
  });

  it("is written in each of two new rows, none refused", async () => {
    const lines = ["insert 2 rows after 3", "A4: Churn", "B4: 1", "A5: Quern", "B5: 4"];
    const file = await openedWith("Strake2", strake(), ROW_3, lines);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(saved.text).not.toContain("Not written");
    for (const said of ["B4 (new row) → 1", "A5 (new row) → Quern", "B5 (new row) → 4"]) expect(saved.text).toContain(said);
    expect(cellsOf(file)).toMatchObject({
      A4: "Churn",
      B4: "1",
      A5: "Quern",
      B5: "4",
      A6: "Sieve",
      B6: "1",
      A7: "Ladle",
      B7: "4",
      A8: "Flask",
      B8: "2",
      B9: "=SUM(B2:B8) → 17",
    });
    expect(await settled(file, "Strake")).toEqual({ again: expect.stringContaining("Nothing to save"), same: true });
  });

  it("away from the insert line, is named not written with a line for each row it could mean", async () => {
    const file = await openedWith("Strake3", strake(), ROW_3, ["insert 1 row after 3", "A4: Churn"]);
    const path = sheetOf(file, "Strake");
    writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\nB4: 1\n`);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain("line 13: B4: 1: row 4 is both the row `insert 1 row after 3` adds");
    expect(saved.text).toContain("write `B4: 1` for the new row, or `B5: 1` for the row that was 4");
  });
});

/** Sheet "Thole", laid out a cell a line: row 3 has no A cell, so its first line is B3's. */
function thole(): XSheet {
  const s = new XSheet("Thole");
  s.put(1, 1, { v: "Ewer" });
  s.put(1, 3, { v: 3 });
  s.put(2, 1, { v: "Urn" });
  s.put(2, 2, { v: 2 });
  s.put(3, 2, { v: 1 });
  s.put(3, 3, { f: "B3*2", v: 2 });
  s.put(4, 1, { v: "Ladle" });
  return s;
}

describe("the folder's own cell line left right under a new row's lines", () => {
  it("stays that cell's, which the insert moves down, and the receipt says it read it so", async () => {
    const file = await openedWith("Thole1", thole(), "B2: 2", ["insert 1 row after 2", "A3: Sieve"]);
    expect(readFileSync(sheetOf(file, "Thole"), "utf8")).toContain("\nA3: Sieve\nB3: 1\n");
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    const said = "sheets/Thole.md line 8, B3: 1, is read as the folder's own line for B3, which this save moves to B4";
    expect(saved.text).toContain(`${said}, not as the new row's B3`);
    expect(cellsOf(file)).toEqual({
      A1: "Ewer",
      C1: "3",
      A2: "Urn",
      B2: "2",
      A3: "Sieve",
      B4: "1",
      C4: "=B4*2 → 2",
      A5: "Ladle",
    });
  });
});
