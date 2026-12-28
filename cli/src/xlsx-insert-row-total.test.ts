// A row inserted at the foot of a block, above its total row, takes the row total of the row above it, a formula over
// that row's own cells, whatever stands below, and the other formulas of the row above as a row of the block the
// total row totals, which takes it in; the receipt names each. The folder draws a column's formula as a range line
// only over the cells that hold it, so a cell that holds something else or nothing is never read as the formula's.
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

const NO_RENDERER = { PATH: "" };
const ITEMS = ["Oars", "Ropes", "Sails"];
const MONTHS = ["C", "D", "E"];
const dirs: string[] = [];
afterEach(() => {
  for (const d of dirs.splice(0)) rmSync(d, { recursive: true, force: true });
});

/**
 * The sheet as cell lines: a header of a code, three months and a Total column F, then three blocks of three rows,
 * each with a total row: hire (months worked out from crews, a Total of its own row), crews (typed, no Total), and
 * fuel (as hire).
 */
function boatLines(): string[] {
  const out = ["A1: Item", "B1: Code", ...MONTHS.map((c, m) => `${c}1: M${m + 1}`), "F1: Total"];
  const crew = (k: number, m: number): number => 1 + ((k + m) % 3);
  const block = (top: number, title: string, cell: (k: number, c: string, m: number) => string, total: boolean) => {
    out.push(`A${top}: ${title}`);
    ITEMS.forEach((item, k) => {
      const r = top + 1 + k;
      out.push(`A${r}: ${item}`, `B${r}: K${k + 1}`, ...MONTHS.map((c, m) => `${c}${r}: ${cell(k, c, m)}`));
      if (total) out.push(`F${r}: =SUM(C${r}:E${r})`);
    });
    const t = top + 4;
    out.push(`A${t}: ${title} total`, ...MONTHS.map((c) => `${c}${t}: =SUM(${c}${top + 1}:${c}${t - 1})`));
    if (total) out.push(`F${t}: =SUM(F${top + 1}:F${t - 1})`);
  };
  block(2, "Hire", (k, c) => `=${c}${9 + k}*40`, true);
  block(8, "Crews", (k, _c, m) => String(crew(k, m)), false);
  block(14, "Fuel", (k, c) => `=${c}${9 + k}*9`, true);
  return out;
}

const sheetPath = (file: string): string => join(`${file}.ao`, "sheets/Sheet1.md");

/** A new workbook of the sheet's lines, saved and opened again: its path. */
async function boats(): Promise<string> {
  const dir = mkdtempSync(join(tmpdir(), "ao-test-"));
  dirs.push(dir);
  const file = join(dir, "Boats.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  writeFileSync(sheetPath(file), `${boatLines().join("\n")}\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  expect((await runAo(["close", file], NO_RENDERER)).exit).toBe(0);
  await runAo(["open", file], NO_RENDERER);
  return file;
}

/** The saved sheet's column F from row 3 to 8: a formula as written with its stored value, else the value. */
function totals(file: string): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return [3, 4, 5, 6, 7, 8].map((row) => {
    const c = s?.cells.get(row, 6);
    const v = c?.cached;
    const shown = v == null ? "" : v.kind === "number" ? String(v.n) : v.kind;
    return c?.formula == null ? shown : `=${c.formula.stored} → ${shown}`;
  });
}

/** The range lines of column F in the sheet's file. */
const fLines = (text: string): string[] => text.split("\n").filter((l) => /^F\d+:F\d+:/u.test(l));

describe("a row inserted above a block's total row", () => {
  it("takes the row total and the formulas of the row above, and the total row takes it in", async () => {
    const file = await boats();
    const text = readFileSync(sheetPath(file), "utf8");
    const row5 = /\n5 \| Sails[^\n]*\n/u.exec(text)?.[0] ?? "";
    expect(row5).not.toBe("");
    writeFileSync(sheetPath(file), text.replace(row5, `${row5}+ | Masts | K4\n`));
    const r = await runAo(["save", file], NO_RENDERER);
    expect(r.exit).toBe(0);
    expect(r.text).toContain("Sheet1!F6 takes the formula of F5, over its own row");
    expect(r.text).toContain("Sheet1!C6 takes the formula of C5, as a row of the block C7 totals");
    expect(r.text).not.toContain("left empty");
    const after = readFileSync(sheetPath(file), "utf8");
    writeFileSync(sheetPath(file), after.replace(/\n6 \| Masts \| K4 \|[^\n]*\n/u, "\n6 | Masts | K4 | 7 | 8 | 9 | →\n"));
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
    expect(totals(file)).toEqual([
      "=SUM(C3:E3) → 240",
      "=SUM(C4:E4) → 240",
      "=SUM(C5:E5) → 240",
      "=SUM(C6:E6) → 24",
      "=SUM(F3:F6) → 744",
      "",
    ]);
  });

  it("is never under a range line of a column formula it does not hold", async () => {
    const file = await boats();
    expect(fLines(readFileSync(sheetPath(file), "utf8"))).toEqual([
      "F3:F5: =SUM(C3:E3)",
      "F15:F17: =SUM(C15:E15)",
    ]);
  });
});

describe("two rows inserted in one save", () => {
  it("name each the row above it as the folder numbers it", async () => {
    const file = await boats();
    const text = readFileSync(sheetPath(file), "utf8");
    const sails = (block: string): string => /\n\d+ \| Sails[^\n]*\n/u.exec(block)?.[0] ?? "";
    const [hire, fuel] = [sails(text), sails(text.slice(text.indexOf("\n15 |")))];
    expect(hire).toContain("\n5 | Sails");
    expect(fuel).toContain("\n17 | Sails");
    const both = text.replace(hire, `${hire}+ | Masts | K4\n`).replace(fuel, `${fuel}+ | Masts | K4\n`);
    writeFileSync(sheetPath(file), both);
    const r = await runAo(["save", file], NO_RENDERER);
    expect(r.exit).toBe(0);
    expect(r.text).toContain('row 6 inserted after row 5 ("Sails")');
    expect(r.text).toContain('row 18 inserted after row 17 ("Sails")');
  });
});
