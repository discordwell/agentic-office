// New rows in two places of one block whose last column is a formula down it, and a total below: the insert at the
// block's end grows the total, and the one above it moves that total on. A cell typed over the column's formula in a
// new row is written, and the receipt names the grown total by its place and its formula in the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Kiln": a firing's pots and their glaze, twice the pots, in rows 2 to 5, and both sums in row 6. */
async function kiln() {
  const s = new XSheet("Kiln");
  s.line(1, 1, [{ v: "Firing" }, { v: "Pots" }, { v: "Glaze" }]);
  for (let r = 2; r <= 5; r++) s.line(r, 1, [{ v: `F${r}` }, { v: 10 * r }, { f: `B${r}*2`, v: 20 * r }]);
  s.line(6, 1, [{ v: "Total" }, { f: "SUM(B2:B5)", v: 140 }, { f: "SUM(C2:C5)", v: 280 }]);
  const file = bookFile("Kiln.xlsx", [s]);
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "sheets/Kiln.md");
  return {
    async save(change: (text: string) => string) {
      writeFileSync(path, change(readFileSync(path, "utf8")));
      return runAo(["save", file], NO_RENDERER);
    },
    formula(at: string): string | undefined {
      const m = modelOf(new Uint8Array(readFileSync(file)));
      if (typeof m === "string") throw new Error(m);
      return m.model.sheets[0]?.cells.get(Number(at.slice(1)), at.charCodeAt(0) - 64)?.formula?.stored;
    },
  };
}

it.each([
  [
    "`+ |` lines",
    (t: string) => t.replace(/^2 \|.*$/mu, "$&\n+ | N1 | 5").replace(/^5 \|.*$/mu, "$&\n+ | N2 | 60 | =B4*3"),
  ],
  [
    "insert lines",
    (t: string) => `${t}insert 1 row after 2\nA3: N1\nB3: 5\ninsert 1 row after 5\nA6: N2\nB6: 60\nC6: =B4*3\n`,
  ],
])("a formula of its own goes in a new row at the block's end beside a new row above: %s", async (_, change) => {
  const b = await kiln();
  const r = await b.save(change);
  expect(r.exit).toBe(0);
  // Row 4 as laid out is row 5 now, and the second new row is row 7.
  expect(["C3", "C5", "C7", "C8"].map((at) => b.formula(at))).toEqual(["B3*2", "B5*2", "B5*3", "SUM(C2:C7)"]);
  expect(r.text).toContain("grown to take the rows: Kiln!B8 to =SUM(B2:B7), Kiln!C8 to =SUM(C2:C7)");
});

it("a cell line in a new row that types the formula its column fills is said to be the one the row took with the insert", async () => {
  const b = await kiln();
  const r = await b.save((t) => `${t}insert 1 row after 5\nA6: N2\nB6: 60\nC6: =B6*2\n`);
  expect(r.exit).toBe(0);
  expect(b.formula("C6")).toBe("B6*2");
  expect(r.text).toMatch(/line \d+: the formulas in column C are those of the rows beside, which the new rows took with the insert/u);
  expect(r.text).not.toMatch(/=B6\*2|as laid out/u);
});
