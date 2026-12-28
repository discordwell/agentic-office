// A new row inside a region takes its formula columns' fill from the insert itself; a cell line of the new row in such
// a column, a formula or a typed value, is written over that fill, since nothing changed under it: the agent's line
// wins over the insert's own fill.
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

/** Sheet "Loom": a yarn a row, its spools, in C twice the spools, and the spools summed under them. */
function loom(): XSheet {
  const s = new XSheet("Loom");
  s.line(1, 1, [{ v: "Yarn" }, { v: "Spools" }, { v: "Twice" }]);
  const rows: [string, number][] = [
    ["Warp", 3],
    ["Twill", 2],
    ["Skein", 1],
    ["Hank", 4],
    ["Selvage", 2],
  ];
  rows.forEach(([yarn, n], k) =>
    s.line(k + 2, 1, [{ v: yarn }, { v: n }, { f: `B${k + 2}*2`, v: n * 2 }]),
  );
  s.line(7, 1, [{ v: "All" }, { f: "SUM(B2:B6)", v: 12 }]);
  return s;
}

const sheetOf = (file: string): string => join(`${file}.ao`, "sheets", "Loom.md");

/** Rows 4 and 5 of the saved sheet: each cell's value, a formula as stored with its value. */
function newRows(file: string): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return [4, 5].map((row) =>
    [...(s?.cells.row(row) ?? [])]
      .map((c) => {
        const v = c.cached;
        const shown = v?.kind === "number" ? String(v.n) : v?.kind === "text" ? v.s : "";
        return c.formula === null ? shown : `=${c.formula.stored} → ${shown}`;
      })
      .join(" | "),
  );
}

/** The book opened, `added` right under Twill's row line, and saved. */
async function saved(
  name: string,
  added: readonly string[],
): Promise<{ file: string; text: string; exit: number }> {
  const file = bookFile(`${name}.xlsx`, [loom()]);
  await runAo(["open", file], NO_RENDERER);
  const text = readFileSync(sheetOf(file), "utf8");
  const twill = "3 | Twill | 2 | → 4";
  expect(text).toContain(`\n${twill}\n`);
  const edited = text.replace(`\n${twill}\n`, `\n${[twill, ...added].join("\n")}\n`);
  writeFileSync(sheetOf(file), edited);
  const s = await runAo(["save", file], NO_RENDERER);
  return { file, text: s.text, exit: s.exit };
}

const WRITTEN = { exit: 0, refused: false };

describe("a new row's cell line in a formula column the insert fills", () => {
  it("a formula under a row line is written over the fill", async () => {
    const s = await saved("Loom1", ["insert 1 row after 3", "4 | Bobbin | 2", "C4: =B4*3"]);
    expect({ exit: s.exit, refused: s.text.includes("Not written") }).toEqual(WRITTEN);
    expect(newRows(s.file)).toEqual(["Bobbin | 2 | =B4*3 → 6", "Skein | 1 | =B5*2 → 2"]);
    const again = await runAo(["save", s.file], NO_RENDERER);
    expect(again.text).toContain("Nothing to save");
    const copy = copied(s.file, "fresh.xlsx");
    await runAo(["open", copy], NO_RENDERER);
    expect(readFileSync(sheetOf(copy), "utf8")).toBe(readFileSync(sheetOf(s.file), "utf8"));
  });

  it("a range line over two new rows is written over the fill, each row its own", async () => {
    const s = await saved("Loom2", [
      "insert 2 rows after 3",
      "4 | Bobbin | 2",
      "5 | Heddle | 1",
      "C4:C5: =B4*3",
    ]);
    expect({ exit: s.exit, refused: s.text.includes("Not written") }).toEqual(WRITTEN);
    expect(newRows(s.file)).toEqual(["Bobbin | 2 | =B4*3 → 6", "Heddle | 1 | =B5*3 → 3"]);
  });

  it("a typed value is written over the fill", async () => {
    const s = await saved("Loom3", ["insert 1 row after 3", "A4: Bobbin", "B4: 2", "C4: 5"]);
    expect({ exit: s.exit, refused: s.text.includes("Not written") }).toEqual(WRITTEN);
    expect(newRows(s.file)[0]).toBe("Bobbin | 2 | 5");
  });
});
