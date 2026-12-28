// A new column's formula that reads the row above it reads the row above on every row, also where the same save puts a
// row in right under the header or deletes the first row of data: the distance is the one the line gives, not the one
// the moved first row is left with. Each result is read from the saved file.
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

const NO_RENDERER = { PATH: "" };
const dirs: string[] = [];
afterEach(() => {
  for (const d of dirs.splice(0)) rmSync(d, { recursive: true, force: true });
});

/** Column D of a sheet of days, what came in and what went out, after `lines` were saved: each formula → its value. */
async function newColumn(...lines: string[]): Promise<{ text: string; cells: string[] }> {
  const dir = mkdtempSync(join(tmpdir(), "ao-test-"));
  dirs.push(dir);
  const file = join(dir, "Till.xlsx");
  const path = join(`${file}.ao`, "sheets/Sheet1.md");
  await runAo(["new", file], NO_RENDERER);
  const rows = [2, 3, 4, 5].map((r) => `${r} | Day ${r - 1} | ${r * 10} | ${r * 3}`);
  writeFileSync(path, `${["1 | Day | In | Out", ...rows].join("\n")}\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  writeFileSync(path, `${readFileSync(path, "utf8")}\n${lines.join("\n")}\n`);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit, r.text).toBe(0);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  const cells = (s?.cells.rowNumbers() ?? []).map((row) => {
    const c = s?.cells.get(row, 4);
    const v = c?.cached;
    const shown = v == null ? "" : v.kind === "number" ? String(v.n) : v.kind === "text" ? v.s : v.kind;
    return c?.formula == null ? shown : `=${c.formula.stored} → ${shown}`;
  });
  return { text: r.text, cells };
}

const BALANCE = 'insert 1 column after C · header "Balance" · formula =N(D1)+B2-C2';
const STEP = 'insert 1 column after C · header "Step" · formula =B2-N(B1)';
const TOP = ["insert 1 row after 1", "A2: Day 0", "B2: 5", "C2: 1"];

it("a row put in under the header starts the running balance", async () => {
  const { cells, text } = await newColumn(BALANCE, ...TOP);
  expect(cells).toEqual([
    "Balance",
    "=N(D1)+B2-C2 → 4",
    "=N(D2)+B3-C3 → 18",
    "=N(D3)+B4-C4 → 39",
    "=N(D4)+B5-C5 → 67",
    "=N(D5)+B6-C6 → 102",
  ]);
  expect(text).not.toContain("#REF!");
  expect(text).toContain("D2:D6 filled with =N(D1)+B2-C2");
});

it("a row put in under the header is the row above the first there was", async () => {
  const { cells } = await newColumn(STEP, ...TOP);
  expect(cells.slice(0, 4)).toEqual(["Step", "=B2-N(B1) → 5", "=B3-N(B2) → 15", "=B4-N(B3) → 10"]);
});

it("the first row of data deleted leaves the next one to start the running balance", async () => {
  const { cells } = await newColumn(BALANCE, "delete row 2");
  expect(cells).toEqual(["Balance", "=N(D1)+B2-C2 → 21", "=N(D2)+B3-C3 → 49", "=N(D3)+B4-C4 → 84"]);
});

it("a formula that names a row by its $ goes with that row", async () => {
  const { cells } = await newColumn('insert 1 column after C · header "Share" · formula =B2/B$2', ...TOP);
  expect(cells.slice(0, 4)).toEqual(["Share", "=B2/B$3 → 0.25", "=B3/B$3 → 1", "=B4/B$3 → 1.5"]);
});
