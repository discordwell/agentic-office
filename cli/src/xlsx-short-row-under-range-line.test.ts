// A column's formula stands on a range line, and each row shows the cell as `→` and its value. Rows written again
// without that column, under the range line that still gives it, keep the formula, and the receipt says so; a cell
// emptied in one row among the others is emptied. Each result is read from the saved file.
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
const HOUNDS: readonly [string, number][] = [
  ["Whippet", 3],
  ["Saluki", 5],
  ["Lurcher", 1],
  ["Borzoi", 7],
  ["Brach", 2],
];

/** Sheet "Bilge": five hounds, their paces, and whether each is brisk, by one formula down column C. */
function bilge(): XSheet {
  const s = new XSheet("Bilge");
  s.line(1, 1, [{ v: "Hound" }, { v: "Paces" }, { v: "Brisk" }]);
  HOUNDS.forEach(([name, n], k) =>
    s.line(2 + k, 1, [
      { v: name },
      { v: n },
      { f: `IF(B${2 + k}>4,"Yes","No")`, v: n > 4 ? "Yes" : "No" },
    ]),
  );
  return s;
}

/** The book saved after `edit` rewrote its sheet's file: the file, the folder's text before, the receipt. */
async function saved(
  edit: (text: string) => string,
): Promise<{ file: string; before: string; text: string }> {
  const file = bookFile("Bilge.xlsx", [bilge()]);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const path = join(`${file}.ao`, "sheets", "Bilge.md");
  const before = readFileSync(path, "utf8");
  const after = edit(before);
  expect(after).not.toBe(before);
  writeFileSync(path, after);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(0);
  return { file, before, text: r.text };
}

/** Column C's formulas, rows 2 to 6: null for a cell that holds none. */
function formulas(file: string): (string | null)[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  return HOUNDS.map((_, k) => m.model.sheets[0]?.cells.get(2 + k, 3)?.formula?.stored ?? null);
}

const ALL = HOUNDS.map((_, k) => `IF(B${2 + k}>4,"Yes","No")`);
/** Each row line of the rows `rows` cut before column C. */
const cut = (text: string, rows: readonly number[]): string =>
  text.replace(/^(\d+) \| ([^|\n]*) \| ([^|\n]*) \| .*$/gmu, (line, row: string, a: string, b: string) =>
    rows.includes(Number(row)) ? `${row} | ${a} | ${b}` : line,
  );

describe("a column whose formula a range line holds", () => {
  it("keeps the formula where every row line stops before the column, and the receipt says why", async () => {
    const { file, before, text } = await saved((t) => cut(t, [2, 3, 4, 5, 6]));
    expect(before).toContain('C2:C6: =IF(B2>4,"Yes","No")');
    expect(formulas(file)).toEqual(ALL);
    expect(text).toContain(
      "C2:C6 keeps its line's formula: every row line leaves column C empty while the line for C2:C6 stands; to empty the column, delete that line too",
    );
    expect(text).not.toContain("(empty)");
  });

  it("empties the cell of the one row whose line stops before the column", async () => {
    const { file, text } = await saved((t) => cut(t, [5]));
    expect(formulas(file)).toEqual(ALL.map((f, k) => (k === 3 ? null : f)));
    expect(text).toContain("C5 → Yes → (empty)");
  });
});
