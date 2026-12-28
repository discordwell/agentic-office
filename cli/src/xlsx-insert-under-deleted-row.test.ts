// A row inserted after a row the same save deletes is put between that row and the one below it, so its formula
// columns take the formula of the cells it was put between when they hold one form, as a row inserted between two
// kept rows does: the deleted row's formula, moved to the new row. Each result is read from the saved file.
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
 * Sheet "Bilge": rigging a row, what is lashed and stowed, and in D their difference: rows 2 and 3 rounded to one
 * place when `round`, else plain, row 4 a word, rows 5 to 7 plain.
 */
function bilge(round: boolean): XSheet {
  const s = new XSheet("Bilge");
  s.line(1, 1, ["Rigging", "Lashed", "Stowed", "Ballast"].map((v) => ({ v })));
  const rows: [string, number, number][] = [
    ["Thole", 9.25, 2],
    ["Thwart", 8.74, 3],
    ["Strake", 5, 1],
    ["Spar", 7, 2],
    ["Cleat", 6, 4],
    ["Tiller", 4, 1.5],
  ];
  rows.forEach(([name, a, b], k) => {
    const r = k + 2;
    const plain = { f: `B${r}-C${r}`, v: a - b };
    const rounded = { f: `ROUND(B${r}-C${r},1)`, v: Math.round((a - b) * 10) / 10 };
    const d = r === 4 ? { v: "heel" } : round && r < 4 ? rounded : plain;
    s.line(r, 1, [{ v: name }, { v: a }, { v: b }, d]);
  });
  return s;
}

/** Column A and D of rows 2 to 5 as saved: a value, or a formula as stored with its value. */
function saved(file: string): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return [2, 3, 4, 5].flatMap((row) =>
    [1, 4].map((col) => {
      const c = s?.cells.get(row, col);
      const v = c?.cached;
      const shown = v?.kind === "number" ? String(v.n) : v?.kind === "text" ? v.s : "";
      return c?.formula == null ? shown : `=${c.formula.stored} → ${shown}`;
    }),
  );
}

/** The book saved after `edit` of its sheet file; the save's exit code and the file. */
async function edited(round: boolean, edit: (text: string) => string): Promise<[number, string]> {
  const file = bookFile("Bilge.xlsx", [bilge(round)]);
  await runAo(["open", file], NO_RENDERER);
  const sheet = join(`${file}.ao`, "sheets", "Bilge.md");
  writeFileSync(sheet, edit(readFileSync(sheet, "utf8")));
  return [(await runAo(["save", file], NO_RENDERER)).exit, file];
}

const NEW = ["insert 1 row after 2", "A3: Batten", "B3: 3.27", "C3: 1"];

/** Row 2's line, whatever it holds, put in place of by `lines`. */
const overRowTwo =
  (...lines: string[]) =>
  (text: string): string => {
    expect(text).toMatch(/\n2 \| Thole \| [^\n]*\n/u);
    return text.replace(/\n2 \| Thole \| [^\n]*\n/u, `\n${lines.join("\n")}\n`);
  };

/** Batten in row 2 with the rounded formula, Thwart under it, the word, and the plain rows as they were. */
const ROUNDED = [
  "Batten",
  "=ROUND(B2-C2,1) → 2.3",
  "Thwart",
  "=ROUND(B3-C3,1) → 5.7",
  "Strake",
  "heel",
  "Spar",
  "=B5-C5 → 5",
];

describe("a row inserted after a row the same save deletes", () => {
  it("takes the formula of a changed range line whose first row that is", async () => {
    const [exit, file] = await edited(false, (text) => {
      expect(text).toContain("\nD2:D3: =B2-C2\n");
      const ranged = text.replace("\nD2:D3: =B2-C2\n", "\nD2:D3: =ROUND(B2-C2,1)\n");
      return overRowTwo(...NEW)(ranged);
    });
    expect(exit).toBe(0);
    expect(saved(file)).toEqual(ROUNDED);
  });

  it("takes the formula the deleted row and the row below it hold, its line removed", async () => {
    const [exit, file] = await edited(true, overRowTwo(...NEW));
    expect(exit).toBe(0);
    expect(saved(file)).toEqual(ROUNDED);
  });

  it("takes the formula the deleted row and the row below it hold, by a delete line", async () => {
    const [exit, file] = await edited(true, (text) => {
      const row = /\n(2 \| Thole \| [^\n]*)\n/u.exec(text)?.[1] ?? "";
      return overRowTwo(row, ...NEW)(`${text.replace(/\n+$/u, "")}\ndelete row 2\n`);
    });
    expect(exit).toBe(0);
    expect(saved(file)).toEqual(ROUNDED);
  });
});
