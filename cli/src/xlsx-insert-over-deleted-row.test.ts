// A row inserted right above a row the same save deletes is put between the row above it and that row, so its formula
// columns take the formula of the cells it was put between when they hold one form, as a row inserted between two
// kept rows does, not the formula of the rows the delete leaves around it. Each result is read from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Spars, what is lashed and stowed, and in D their difference: rounded in rows 2 and 3, a word in 4, plain below. */
const SPARS: readonly (readonly [string, number, number, string])[] = [
  ["strop", 9.25, 2, "=ROUND(B2-C2,1)"],
  ["sprit", 8.74, 3, "=ROUND(B3-C3,1)"],
  ["boom", 5, 1, "heel"],
  ["gaff", 7, 2, "=B5-C5"],
  ["jib", 6, 4, "=B6-C6"],
  ["luff", 4, 1.5, "=B7-C7"],
];

const sheetPath = (file: string): string => join(`${file}.ao`, "sheets/Sheet1.md");

async function book(): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Spars.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const rows = SPARS.flatMap(([name, a, b, d], k) =>
    [name, a, b, d].map((v, j) => `${"ABCD"[j] ?? "A"}${k + 2}: ${v}`),
  );
  writeFileSync(sheetPath(file), `A1: Spar\nB1: Lashed\nC1: Stowed\nD1: Slack\n${rows.join("\n")}\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  expect((await runAo(["close", file], NO_RENDERER)).exit).toBe(0);
  await runAo(["open", file], NO_RENDERER);
  return file;
}

/** Columns A and D of rows 2 to 4 as saved: a value, or a formula as stored with its value. */
function saved(file: string): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return [2, 3, 4].flatMap((row) =>
    [1, 4].map((col) => {
      const c = s?.cells.get(row, col);
      const v = c?.cached;
      const shown = v?.kind === "number" ? String(v.n) : v?.kind === "text" ? v.s : "";
      return c?.formula == null ? shown : `=${c.formula.stored} → ${shown}`;
    }),
  );
}

/** A row inserted after strop's row 2, between the two rounded rows, its cells under the insert line. */
const NEW = "insert 1 row after 2\nA3: bowsprit\nB3: 3.27\nC3: 1\n";

/** The sheet file with `change` applied, then saved: the exit code. */
async function save(file: string, change: (text: string) => string): Promise<number> {
  writeFileSync(sheetPath(file), change(readFileSync(sheetPath(file), "utf8")));
  return (await runAo(["save", file], NO_RENDERER)).exit;
}

const ROUNDED = ["strop", "=ROUND(B2-C2,1) → 7.3", "bowsprit", "=ROUND(B3-C3,1) → 2.3", "boom", "heel"];

describe("a row inserted right above a row the same save deletes", () => {
  it("takes the rounded formula of the rows it was put between, the row below deleted by a delete line", async () => {
    const file = await book();
    expect(await save(file, (t) => `${t.replace(/(\n2 \| strop[^\n]*\n)/u, `$1${NEW}`)}delete row 3\n`)).toBe(0);
    expect(saved(file)).toEqual(ROUNDED);
  });

  it("takes it too when the row below is deleted by removing its line", async () => {
    const file = await book();
    const change = (t: string): string =>
      t.replace(/(\n2 \| strop[^\n]*\n)/u, `$1${NEW}`).replace(/\n3 \| sprit[^\n]*\n/u, "\n");
    expect(await save(file, change)).toBe(0);
    expect(saved(file)).toEqual(ROUNDED);
  });
});
