// Two tables side by side with an empty column between them: a row of the one is not said to leave the other's columns
// empty, and a total under the shorter one is held to that table's rows alone. A formula that picks its rows, several
// ranges or cells of one column, leaves the others out on purpose and is not said to cover part of them.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const NAMES = ["Quince", "Medlar", "Damson", "Bullace"];

/** Ten watches in A3:D13, the last eight with no one named, and four people's loads in F3:H7. */
function watches(): XSheet {
  const s = new XSheet("Watches");
  s.line(3, 1, ["Watch", "Hours", "Who", "Notes"].map((v) => ({ v })));
  s.line(3, 6, ["Name", "Watches", "Load"].map((v) => ({ v })));
  for (let r = 4; r <= 13; r++) {
    s.line(r, 1, [{ v: r - 3 }, { v: 4 }]);
    if (r <= 5) s.line(r, 3, [{ v: "Quince" }, { v: "Posted" }]);
  }
  NAMES.forEach((v, k) => s.line(k + 4, 6, [{ v }, { v: k + 1 }, { f: `G${k + 4}*0.5`, v: (k + 1) / 2 }]));
  return s;
}

/** What the save of `edit`'s lines says of cells left empty and of totals over part of their rows. */
async function said(edit: (text: string) => string): Promise<string[]> {
  const file = bookFile("Watches.xlsx", [watches()]);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const path = join(`${file}.ao`, "sheets", "Watches.md");
  const was = readFileSync(path, "utf8");
  const now = edit(was);
  expect(now).not.toBe(was);
  writeFileSync(path, now);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(0);
  return r.text.split("\n").filter((l) => /which this save wrote, leaves| covers /u.test(l));
}

/** Rows 6 to 13 of the watches given a name and a note, and `right` the cells of F to H on some of them. */
const named =
  (right: Readonly<Record<number, string>> = {}) =>
  (text: string): string =>
    text.replace(/^(\d+) \| (\d+) \| 4\b.*$/gmu, (l, row: string, watch: string) => {
      if (Number(row) < 6) return l;
      const own = right[Number(row)] ?? l.split(" | ").slice(6).join(" | ");
      return `${row} | ${watch} | 4 | Medlar | Posted${own === "" ? "" : ` |  | ${own}`}`;
    });

describe("two tables side by side", () => {
  it("hold a row written in the longer one to its own columns", async () => {
    expect(await said(named())).toEqual([]);
  });

  it("hold a row written in the shorter one to its own columns", async () => {
    expect(await said(named({ 8: "Greengage | 5" }))).toEqual([
      '- Watches row 8, which this save wrote, leaves H8 ("Load") empty, where every other data row of F3:H8 fills its column',
    ]);
  });

  it("hold a total to the rows of the table it stands under", async () => {
    expect(await said(named({ 11: "Total |  | =SUM(H4:H7)" }))).toEqual([]);
    expect(await said(named({ 11: "Total |  | =SUM(H4:H6)" }))).toEqual([
      "- a total leaves out rows above it: Watches!H11 covers H4:H6, not H4:H7",
    ]);
  });

  it("say nothing of rows a formula leaves out by naming those it reads", async () => {
    expect(await said(named({ 11: "Load spread |  | =MAX(H4:H5,H7)-MIN(H4:H5,H7)" }))).toEqual([]);
  });
});
