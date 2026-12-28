// An insert line of a sheet's file that no save reads, with the new row's lines under it. Those lines name the new row
// by its number, which is the number of a row the folder shows: they wait with the insert line, and that row keeps
// what it holds. "below" and "above" are read as after and before. Each result is read from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const LAID = ["Thing Count", "Rope 10", "Oar 20", "Keel 30", "Sail 40", "Total =SUM(B2:B5)"];

/** Sheet "Loft": a thing and how many a row, rows 2 to 5, and their sum in row 6. */
async function loft() {
  const s = new XSheet("Loft");
  s.line(1, 1, [{ v: "Thing" }, { v: "Count" }]);
  ["Rope", "Oar", "Keel", "Sail"].forEach((n, k) => s.line(k + 2, 1, [{ v: n }, { v: 10 * (k + 1) }]));
  s.line(6, 1, [{ v: "Total" }, { f: "SUM(B2:B5)", v: 100 }]);
  const file = bookFile("Loft.xlsx", [s]);
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "sheets/Loft.md");
  return {
    async save(change: (text: string) => string) {
      writeFileSync(path, change(readFileSync(path, "utf8")));
      return runAo(["save", file], NO_RENDERER);
    },
    /** Each row's cells, "Rope 10", a formula as stored. */
    rows(): string[] {
      const m = modelOf(new Uint8Array(readFileSync(file)));
      if (typeof m === "string") throw new Error(m);
      const cells = m.model.sheets[0]?.cells;
      return (cells?.rowNumbers() ?? []).map((r) =>
        (cells?.row(r) ?? [])
          .map((c) => (c.formula !== null ? `=${c.formula.stored}` : c.cached?.kind === "text" ? c.cached.s : c.cached?.kind === "number" ? c.cached.n : ""))
          .join(" "),
      );
    },
  };
}

describe("lines under an insert line no save reads", () => {
  it.each([
    ["cell lines at the file's end", (t: string) => `${t}insert 1 row between 3 and 4\nA4: Mast\nB4: 5\n`, 2],
    ["a row line in its place", (t: string) => t.replace(/^4 \|/mu, "insert 1 row between 3 and 4\n4 | Mast | 5\n4 |"), 1],
    [
      "row lines, the rows below given their new numbers",
      (t: string) =>
        t.replace(/^4 \|[^]*$/mu, "insert 1 row between 3 and 4\n4 | Mast | 5\n5 | Keel | 30\n6 | Sail | 40\n7 | Total | =SUM(B2:B6)\n"),
      4,
    ],
  ])("wait with it, and the rows keep what they hold: %s", async (_, change, held) => {
    const b = await loft();
    const r = await b.save(change);
    expect(r.exit).toBe(1);
    expect(b.rows()).toEqual(LAID);
    expect(r.text.match(/stands under line \d+, an insert line no save reads/gu)).toHaveLength(held);
    expect(r.text).toMatch(/: (?:A4: Mast|4 \| Mast \| 5): it stands under line/u);
  });

  it("let the lines after them that name no new row be written", async () => {
    const b = await loft();
    const r = await b.save((t) => `${t}insert 1 row between 3 and 4\nA4: Mast\nD1: Checked\n`);
    expect(r.text).toMatch(/D1 \(empty\) → Checked/u);
    expect(b.rows()).toEqual(["Thing Count Checked", ...LAID.slice(1)]);
  });
});

describe("an insert line in plain words", () => {
  it.each([
    ["insert 1 row below 3", 3],
    ["insert a row above 4", 3],
    ["insert row after row 3", 3],
  ])("%s", async (line, above) => {
    const b = await loft();
    const r = await b.save((t) => `${t}${line}\nA${above + 1}: Mast\nB${above + 1}: 5\n`);
    expect(r.exit).toBe(0);
    expect(b.rows()).toEqual([...LAID.slice(0, above), "Mast 5", ...LAID.slice(above, 5), "Total =SUM(B2:B6)"]);
  });
});

it.each([
  ["insert 1 column after B: Weight | 3 | 4", "write `insert 2 rows after 14`, or `insert 1 column after C ·"],
  ["insert row between 3 and 4", "write `insert 2 rows after 14`, or `insert 1 column after C ·"],
  ["delete 2 rows from 3", "write `delete rows 15 to 16` or `delete column D`"],
  ["Insert hinge | 4", "a row line starts with its sheet row"],
])("a line %s is refused with the form to write", async (line, form) => {
  const b = await loft();
  expect((await b.save((t) => `${t}${line}\n`)).text).toContain(form);
  expect(b.rows()).toEqual(LAID);
});
