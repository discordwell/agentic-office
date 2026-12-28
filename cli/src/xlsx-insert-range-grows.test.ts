// A row inserted inside a column of one formula takes the formula of the cells right above and below it, as a fill
// down writes it, though the column holds another formula besides: a range line changed in the save that inserts rows
// inside it so holds its new formula in every row it grows over, and the receipt names it as the file now numbers it.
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

type Row = readonly [string, number, number, string | null];

/** Sheet "Spar": fore, aft, and in D a formula of each row's own cells, or the text a row has there instead. */
function spar(rows: readonly Row[]): XSheet {
  const s = new XSheet("Spar");
  s.line(1, 1, [{ v: "Spar" }, { v: "Fore" }, { v: "Aft" }, { v: "Batten" }]);
  rows.forEach(([name, fore, aft, d], k) => {
    const r = k + 2;
    const own = d === null ? { f: `B${r}-C${r}`, v: fore - aft } : d.startsWith("=") ? { f: d.slice(1), v: fore } : { v: d };
    s.line(r, 1, [{ v: name }, { v: fore }, { v: aft }, own]);
  });
  return s;
}

const SIX: readonly Row[] = [
  ["Kedge", 9.5, 2.25, null],
  ["Davit", 8, 3, null],
  ["Cleat", 5, 1, "by hand"],
  ["Bitt", 7, 2, null],
  ["Tiller", 6, 4, null],
  ["Hawser", 4, 1.5, null],
];

/** Column D of the saved sheet, row by row from row 2: its formula as stored with its value, else its value. */
function columnD(file: string): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  const out: string[] = [];
  for (const row of (s?.cells.rowNumbers() ?? []).filter((r) => r > 1)) {
    const c = s?.cells.get(row, 4);
    const v = c?.cached;
    const shown = v?.kind === "number" ? String(Math.round(v.n * 100) / 100) : v?.kind === "text" ? v.s : "";
    out.push(c?.formula == null ? shown : `=${c.formula.stored} → ${shown}`);
  }
  return out;
}

const sheetOf = (file: string): string => join(`${file}.ao`, "sheets/Spar.md");

/** The book opened and its sheet file's lines through `edit`. */
async function opened(name: string, rows: readonly Row[], edit: (lines: string[]) => string[]): Promise<string> {
  const file = bookFile(`${name}.xlsx`, [spar(rows)]);
  await runAo(["open", file], NO_RENDERER);
  const lines = readFileSync(sheetOf(file), "utf8").trimEnd().split("\n");
  writeFileSync(sheetOf(file), `${edit(lines).join("\n")}\n`);
  return file;
}

/** `added` right under the line that starts with `at`; the line must be there. */
const under =
  (at: string, ...added: string[]) =>
  (lines: string[]): string[] => {
    expect(lines.some((l) => l.startsWith(at))).toBe(true);
    return lines.flatMap((l) => (l.startsWith(at) ? [l, ...added] : [l]));
  };

/** The line that starts with `at` written as `to`; the line must be there. */
const swapped =
  (at: string, to: string) =>
  (lines: string[]): string[] => {
    expect(lines.some((l) => l.startsWith(at))).toBe(true);
    return lines.map((l) => (l.startsWith(at) ? to : l));
  };

describe("a range line changed in the save that inserts a row inside it twice, beside another range of the column", () => {
  it("holds its new formula in every row it grows over, and the receipt names it as the file now numbers it", async () => {
    const file = await opened("Spar1", SIX, (lines) =>
      [
        swapped("D5:D7: =B5-C5", "D5:D7: =ROUND(B5-C5,1)"),
        under("6 | Tiller", "insert 1 row after 6", "A7: Thole", "B7: 2.25", "C7: 0.5"),
        under("5 | Bitt", "insert 1 row after 5", "A6: Gunwale", "B6: 3.25", "C6: 1"),
      ].reduce((ls, f) => f(ls), lines),
    );
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(columnD(file)).toEqual([
      "=B2-C2 → 7.25",
      "=B3-C3 → 5",
      "by hand",
      "=ROUND(B5-C5,1) → 5",
      "=ROUND(B6-C6,1) → 2.3",
      "=ROUND(B7-C7,1) → 2",
      "=ROUND(B8-C8,1) → 1.8",
      "=ROUND(B9-C9,1) → 2.5",
    ]);
    expect(saved.text).toContain("D5:D7 filled with =ROUND(B5-C5,1), on D5:D9 as the file now numbers it");
    expect(saved.text).not.toContain("unlike the rest of their column");
    expect((await runAo(["save", file], NO_RENDERER)).text).toContain("Nothing to save");
    const copy = copied(file, "fresh.xlsx");
    await runAo(["open", copy], NO_RENDERER);
    expect(readFileSync(sheetOf(copy), "utf8")).toBe(readFileSync(sheetOf(file), "utf8"));
  });

  it("over the column's fewer rows, holds its own formula in the row inserted inside it", async () => {
    const file = await opened("Spar2", SIX, (lines) =>
      [
        swapped("D2:D3: =B2-C2", "D2:D3: =ROUND(B2-C2,1)"),
        under("2 | Kedge", "insert 1 row after 2", "A3: Gunwale", "B3: 3.25", "C3: 1"),
      ].reduce((ls, f) => f(ls), lines),
    );
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
    expect(columnD(file).slice(0, 4)).toEqual([
      "=ROUND(B2-C2,1) → 7.3",
      "=ROUND(B3-C3,1) → 2.3",
      "=ROUND(B4-C4,1) → 5",
      "by hand",
    ]);
  });
});

describe("a row inserted inside a column of one formula whose first row holds a formula of its own", () => {
  it("takes the formula of the rows above and below it, not the first row's", async () => {
    const rows: Row[] = SIX.map((r, k) => (k === 0 ? [r[0], r[1], r[2], "=B2"] : k === 2 ? [r[0], r[1], r[2], null] : r));
    const file = await opened("Spar3", rows, under("5 | Bitt", "insert 1 row after 5", "A6: Gunwale", "B6: 3.25", "C6: 1"));
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
    expect(columnD(file).slice(3, 6)).toEqual(["=B5-C5 → 5", "=B6-C6 → 2.25", "=B7-C7 → 2"]);
  });
});
