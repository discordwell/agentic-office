// A row deleted both ways in one save, its line removed and a delete line naming it, is deleted once, and the advice
// for a line that names a row an insert of the same save adds counts it once: each way it offers, written in the next
// save, stores what the line meant. Each result is read from the saved file.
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

/** Three rows under a header, each with its own formula over its count. */
const SHEET = [
  "A1: Name",
  "B1: Qty",
  "C1: Figure",
  "A2: Wick",
  "B2: 10",
  "C2: =B2*2",
  "A3: Taper",
  "B3: 20",
  "C3: =B3+5",
  "A4: Tallow",
  "B4: 30",
  "C4: =B4-1",
];

const sheetPath = (file: string): string => join(`${file}.ao`, "sheets/Sheet1.md");

/** A new workbook of SHEET, saved and opened again: its path. */
async function book(): Promise<string> {
  const dir = mkdtempSync(join(tmpdir(), "ao-test-"));
  dirs.push(dir);
  const file = join(dir, "Stock.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  writeFileSync(sheetPath(file), `${SHEET.join("\n")}\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  expect((await runAo(["close", file], NO_RENDERER)).exit).toBe(0);
  await runAo(["open", file], NO_RENDERER);
  return file;
}

/** The sheet file with `change` applied to its text. */
function edit(file: string, change: (text: string) => string): void {
  writeFileSync(sheetPath(file), change(readFileSync(sheetPath(file), "utf8")));
}

/** Each of `cells` of the saved sheet: a formula as stored with its value, else the value. */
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

/** Wick's row line removed and `delete row 2` too, a row inserted under Taper, and D4 naming row 4: the receipt. */
async function bothWays(file: string): Promise<string> {
  edit(file, (t) =>
    t
      .replace(/\n2 \| Wick[^\n]*\n/u, "\n")
      .replace(/(\n3 \| Taper[^\n]*\n)/u, "$1insert 1 row after 3\nA4: Snuff\nB4: 7\n")
      .replace(/\n*$/u, "\ndelete row 2\nD4: =B3+B4\n"),
  );
  return (await runAo(["save", file], NO_RENDERER)).text;
}

/** The line a receipt's advice says to write. */
function advice(receipt: string, way: RegExp): string {
  const line = way.exec(receipt)?.[1];
  expect(line).toBeDefined();
  return line ?? "";
}

describe("a row deleted both ways in one save", () => {
  it("is deleted once, and the advice for a line naming the new row counts it once", async () => {
    const file = await book();
    const text = await bothWays(file);
    expect(text).not.toMatch(/overlap/u);
    expect(text).toMatch(
      "row 4 is both the row `insert 1 row after 3` adds and the row laid out as 4, which this save leaves at 4, " +
        "so it is not written and the folder shows them anew: write `D3: =B2+B3` for the new row, or " +
        "`D4: =B2+B4` for the row that was 4",
    );
    expect(saved(file, ["A2", "A3", "B3", "A4", "A5"])).toEqual(["Taper", "Snuff", "7", "Tallow", ""]);
  });

  it("stores the sum of the new row's count and the row above's when the advice for the new row is written", async () => {
    const file = await book();
    const line = advice(await bothWays(file), /write `([^`]+)` for the new row/u);
    edit(file, (t) => `${t.trimEnd()}\n${line}\n`);
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
    expect(saved(file, ["A2", "D2", "A3", "D3", "D4"])).toEqual(["Taper", "", "Snuff", "=B2+B3 → 27", ""]);
  });

  it("stores the sum of the row that was 4 and Taper's when the advice for that row is written", async () => {
    const file = await book();
    const line = advice(await bothWays(file), /`([^`]+)` for the row that was 4/u);
    edit(file, (t) => `${t.trimEnd()}\n${line}\n`);
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
    expect(saved(file, ["A4", "D2", "D3", "D4"])).toEqual(["Tallow", "", "", "=B2+B4 → 50"]);
  });
});
