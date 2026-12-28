// A row inserted at the end of a section, right above the section's subtotal row, is a row of that section: it takes
// the formulas of the row above it, every total that ended at the section's last row takes it in, and the receipt
// says both. Where the row below is no total of the rows above, the receipt says the new row is in no total, with
// the range that would count it. Each result is read from the saved file.
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

const NO_RENDERER = { PATH: "" };
const dirs: string[] = [];
afterEach(() => {
  for (const d of dirs.splice(0)) rmSync(d, { recursive: true, force: true });
});

const CREW = ["Pike", "Carp", "Perch"];

/**
 * Two sections of three crew rows: wages (rate × the quarter's factor in row 3, a year column summing the quarters)
 * under a subtotal row 9, meals (five times the wages) under a subtotal row 15, and a grand total in row 17.
 */
const SECTIONS = [
  "A1: Crew costs",
  "C3: 1",
  "D3: 2",
  "A4: Unit",
  "B4: Rate",
  "C4: Q1",
  "D4: Q2",
  "E4: Year",
  "A5: Wages",
  ...CREW.flatMap((name, k) => [`A${6 + k}: ${name}`, `B${6 + k}: ${10 * (k + 1)}`]),
  "C6:C8: =$B6*C$3",
  "D6:D8: =$B6*D$3",
  "E6:E8: =SUM(C6:D6)",
  "A9: Wages total",
  "C9: =SUM(C6:C8)",
  "D9: =SUM(D6:D8)",
  "E9: =SUM(E6:E8)",
  "A11: Meals",
  ...CREW.map((name, k) => `A${12 + k}: ${name}`),
  "C12:C14: =C6*5",
  "D12:D14: =D6*5",
  "E12:E14: =SUM(C12:D12)",
  "A15: Meals total",
  "C15: =SUM(C12:C14)",
  "D15: =SUM(D12:D14)",
  "E15: =SUM(E12:E14)",
  "A17: Grand total",
  "C17: =C9+C15",
  "D17: =D9+D15",
  "E17: =E9+E15",
];

/**
 * Two sections whose totals stand in their heading rows: wages in rows 3 to 5 totalled in C2, meals in rows 7 to 9
 * totalled in C6.
 */
const HEADED = [
  "A1: Item",
  "C1: Cost",
  "A2: Wages",
  "C2: =SUM(C3:C5)",
  ...CREW.flatMap((name, k) => [`A${3 + k}: ${name}`, `B${3 + k}: ${k + 1}`, `C${3 + k}: =B${3 + k}*10`]),
  "A6: Meals",
  "C6: =SUM(C7:C9)",
  ...CREW.flatMap((name, k) => [`A${7 + k}: ${name}`, `B${7 + k}: ${k + 4}`, `C${7 + k}: =B${7 + k}*10`]),
];

const sheetPath = (file: string): string => join(`${file}.ao`, "sheets/Sheet1.md");

/** A new workbook of `lines`, saved and opened again: its path. */
async function book(lines: readonly string[]): Promise<string> {
  const dir = mkdtempSync(join(tmpdir(), "ao-test-"));
  dirs.push(dir);
  const file = join(dir, "Crew.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  writeFileSync(sheetPath(file), `${lines.join("\n")}\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  expect((await runAo(["close", file], NO_RENDERER)).exit).toBe(0);
  await runAo(["open", file], NO_RENDERER);
  return file;
}

/** The saved sheet's cells at `cells`: a formula as stored with its value, else the value. */
function saved(file: string, cells: readonly string[]): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return cells.map((at) => {
    const [, col = "A", row = "0"] = /^([A-Z])(\d+)$/u.exec(at) ?? [];
    const c = s?.cells.get(Number(row), col.charCodeAt(0) - 64);
    const v = c?.cached;
    const shown = v == null ? "" : v.kind === "number" ? String(v.n) : v.kind === "text" ? v.s : v.kind;
    return c?.formula == null ? shown : `=${c.formula.stored} → ${shown}`;
  });
}

/** The sheet's file with `lines` put right under the line that starts with `under`; the save's exit and receipt. */
async function insertedUnder(file: string, under: string, lines: readonly string[]): Promise<[number, string]> {
  const text = readFileSync(sheetPath(file), "utf8");
  const at = new RegExp(`\\n${under}[^\\n]*\\n`, "u").exec(text);
  expect(at).not.toBeNull();
  const end = (at?.index ?? 0) + (at?.[0].length ?? 0);
  writeFileSync(sheetPath(file), `${text.slice(0, end)}${lines.join("\n")}\n${text.slice(end)}`);
  const said = await runAo(["save", file], NO_RENDERER);
  return [said.exit, said.text];
}

/** Bream's row 9, the wages subtotal now in row 10, and the grand total now in row 18. */
const AFTER = [
  "=$B9*C$3 → 40",
  "=$B9*D$3 → 80",
  "=SUM(C9:D9) → 120",
  "=SUM(C6:C9) → 100",
  "=SUM(D6:D9) → 200",
  "=SUM(E6:E9) → 300",
  "=C10+C16 → 400",
  "=E10+E16 → 1200",
];
const READ = ["C9", "D9", "E9", "C10", "D10", "E10", "C18", "E18"];

describe("a row inserted at the end of a section, above its subtotal", () => {
  it("as a `+ |` line takes the row's formulas and the subtotal takes it in", async () => {
    const file = await book(SECTIONS);
    const [exit, receipt] = await insertedUnder(file, "8 \\| Perch", ["+ | Bream | 40"]);
    expect(exit).toBe(0);
    expect(saved(file, READ)).toEqual(AFTER);
    expect(receipt).toMatch(/C9 takes the formula of C8/u);
    expect(receipt).toContain("C10 to =SUM(C6:C9)");
  });

  it("as an insert line with its values under it does the same", async () => {
    const file = await book(SECTIONS);
    const [exit] = await insertedUnder(file, "8 \\| Perch", ["insert 1 row after 8", "9 | Bream | 40"]);
    expect(exit).toBe(0);
    expect(saved(file, READ)).toEqual(AFTER);
  });

  it("says the row is in no total where the row below totals nothing above it", async () => {
    const file = await book(HEADED);
    const [exit, receipt] = await insertedUnder(file, "5 \\| Perch", ["+ | Bream | 9"]);
    expect(exit).toBe(0);
    expect(saved(file, ["C2", "C6"])).toEqual(["=SUM(C3:C5) → 60", "=B6*10 → 90"]);
    expect(receipt).toContain("row 6 is in no total: C2 totals C3:C5");
    expect(receipt).toContain("make that C3:C6");
  });
});
