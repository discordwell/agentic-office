// A row a workbook save inserts between two cells of one formula takes that formula, and the receipt says so; where
// the cells above and below hold different formulas, or a formula and a value, the new cell is left empty and the
// receipt names it. A cell a new row's line writes is the line's, and the receipt says nothing of it. The rows stand
// under a title and no header row, so they are no block, whose formula columns fill a new row themselves.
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

/**
 * Sheet "Hives": a title, a line for all hives, then four hives by number, 2a split from 2, with their frames and
 * honey, the honey per frame worked out down column D, a running total in E whose formulas read the row above, and in F
 * twice the frames, typed over on row 4.
 */
function hives(): XSheet {
  const s = new XSheet("Hives");
  s.line(1, 1, [{ v: "Hives and their honey" }]);
  s.line(2, 1, [{ v: "All" }, { f: "SUM(B3:B6)", v: 39 }, { f: "SUM(C3:C6)", v: 98 }]);
  const rows: [number | string, number, number, number, number][] = [
    [1, 10, 25, 2.5, 25],
    [2, 8, 16, 2, 41],
    ["2a", 9, 27, 3, 68],
    [3, 12, 30, 2.5, 98],
  ];
  rows.forEach(([hive, frames, honey, per, total], k) => {
    const r = k + 3;
    s.line(r, 1, [
      { v: hive },
      { v: frames },
      { v: honey },
      { f: `C${r}/B${r}`, v: per },
      { f: r === 3 ? "C3" : `E${r - 1}+C${r}`, v: total },
      r === 4 ? { v: 15 } : { f: `B${r}*2`, v: frames * 2 },
    ]);
  });
  return s;
}

/** Each named cell of the saved sheet: a formula as written with its stored value, else the value; "" for none. */
function cells(file: string, ats: readonly string[]): Record<string, string> {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  const out: Record<string, string> = {};
  for (const at of ats) {
    const c = s?.cells.get(Number(at.slice(1)), at.charCodeAt(0) - 64);
    const v = c?.cached;
    const shown =
      v == null ? "" : v.kind === "number" ? String(v.n) : v.kind === "text" ? v.s : v.kind;
    out[at] = c?.formula == null ? shown : `=${c.formula.stored} → ${shown}`;
  }
  return out;
}

/** The workbook opened, `lines` written after the sheet file's line `after`, saved: the receipt. */
async function saved(file: string, after: string, lines: readonly string[]): Promise<string> {
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "sheets/Hives.md");
  const text = readFileSync(path, "utf8");
  expect(text).toContain(`\n${after}\n`);
  writeFileSync(path, text.replace(`\n${after}\n`, `\n${after}\n${lines.join("\n")}\n`));
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(0);
  return r.text;
}

describe("a row inserted between two cells of one formula", () => {
  it("takes the formula, and the receipt names it and each cell left empty between differing neighbours", async () => {
    const file = bookFile("Apiary.xlsx", [hives()]);
    const receipt = await saved(file, "F4: 15", ["insert 1 row after 4"]);
    expect(cells(file, ["D4", "D5", "D6", "E5", "F5", "A6", "B2"])).toEqual({
      D4: "=C4/B4 → 2",
      D5: "=C5/B5 → error",
      D6: "=C6/B6 → 3",
      E5: "",
      F5: "",
      A6: "2a",
      B2: "=SUM(B3:B7) → 39",
    });
    expect(receipt).toContain("Hives!D5 takes the formula of D4 and D6");
    expect(receipt).toContain("Hives!E5 left empty, as E4 and E6 hold different formulas");
    expect(receipt).toContain("Hives!F5 left empty, as F4 holds a value and F6 a formula");
  });

  it("takes it in every row of the insert", async () => {
    const file = bookFile("Apiary.xlsx", [hives()]);
    const receipt = await saved(file, "F4: 15", ["insert 2 rows after 4"]);
    expect(cells(file, ["D5", "D6", "D7"])).toEqual({
      D5: "=C5/B5 → error",
      D6: "=C6/B6 → error",
      D7: "=C7/B7 → 3",
    });
    expect(receipt).toContain("Hives!D5:D6 take the formula of D4 and D7");
  });

  it("is worked out with the values the new row's lines write, which the receipt lists as theirs", async () => {
    const file = bookFile("Apiary.xlsx", [hives()]);
    const receipt = await saved(file, "F4: 15", [
      "insert 1 row after 4",
      "A5: '2b",
      "B5: 6",
      "C5: 21",
      "F5: 20",
    ]);
    expect(cells(file, ["A5", "D5", "E5", "F5"])).toEqual({
      A5: "2b",
      D5: "=C5/B5 → 3.5",
      E5: "",
      F5: "20",
    });
    expect(receipt).toContain("Hives!D5 takes the formula of D4 and D6");
    expect(receipt).toContain("Hives!E5 left empty");
    expect(receipt).not.toContain("Hives!F5 left empty");
    expect(receipt).toContain("F5 (new row) → 20");
  });
});
