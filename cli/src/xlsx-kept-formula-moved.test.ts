// A save that writes part of the folder keeps the lines it did not write for the next save, laid out at the numbers its
// inserts and deletes leave. A kept line's formula moves with them, so the folder never holds a formula in numbers the
// file no longer has, and a save with no edit after it writes nothing new. Each result is read from the saved file.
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

/** Rows under a header, each with its own formula over its count; three, or five with `more`. */
const sheet = (more = false): string[] => [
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
  ...(more ? ["A5: Sconce", "B5: 40", "C5: =B5/2", "A6: Cresset", "B6: 50", "C6: =B6*3"] : []),
];

const sheetPath = (file: string): string => join(`${file}.ao`, "sheets/Sheet1.md");

/** A new workbook of `sheet(more)`, saved and opened again: its path. */
async function book(more = false): Promise<string> {
  const dir = mkdtempSync(join(tmpdir(), "ao-test-"));
  dirs.push(dir);
  const file = join(dir, "Stock.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  writeFileSync(sheetPath(file), `${sheet(more).join("\n")}\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  expect((await runAo(["close", file], NO_RENDERER)).exit).toBe(0);
  await runAo(["open", file], NO_RENDERER);
  return file;
}

/** The sheet file with `edit` applied to its text. */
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

/** The row line of `name` in the sheet file. */
const rowLine = (file: string, name: string): string =>
  readFileSync(sheetPath(file), "utf8")
    .split("\n")
    .find((l) => l.includes(`| ${name} |`)) ?? "";

describe("a line a save keeps after its inserts and deletes", () => {
  it("leaves no formula in the old numbers when a row is deleted both ways and a line naming a new row is refused", async () => {
    const file = await book();
    edit(file, (t) =>
      t
        .replace(/\n2 \| Wick[^\n]*\n/u, "\n")
        .replace(/(\n3 \| Taper[^\n]*\n)/u, "$1insert 1 row after 3\nA4: Snuff\nB4: 7\n")
        .replace(/\n*$/u, "\ndelete row 2\nD4: =B3+B4\n"),
    );
    await runAo(["save", file], NO_RENDERER);
    expect(saved(file, ["A2", "C2", "A3", "C3"])).toEqual(["Taper", "=B2+5 → 25", "Snuff", "=B3+5 → 12"]);
    // No line of the folder holds Taper's formula in the numbers the file had before the delete.
    expect(readFileSync(sheetPath(file), "utf8")).not.toMatch(/Taper \| 20 \| =B3\+5/u);
    await runAo(["save", file], NO_RENDERER);
    expect(saved(file, ["A2", "C2"])).toEqual(["Taper", "=B2+5 → 25"]);
  });

  it("moves a kept row line's formula up with a row deleted above it", async () => {
    const file = await book(true);
    edit(file, (t) =>
      t.replace(/\n3 \| Taper \| 20 \|/u, "\n3 | Taper | 2026-13-40 |").replace(/\n*$/u, "\ndelete row 2\n"),
    );
    const first = await runAo(["save", file], NO_RENDERER);
    expect(first.text).toMatch(/2026-13-40 is no date/u);
    expect(rowLine(file, "Taper")).toBe("2 | Taper | 2026-13-40 | =B2+5");
    const second = await runAo(["save", file], NO_RENDERER);
    expect(second.text).not.toMatch(/=B3\+5/u);
    expect(saved(file, ["A2", "B2", "C2"])).toEqual(["Taper", "20", "=B2+5 → 25"]);
    edit(file, (t) => t.replace("| 2026-13-40 |", "| 22 |"));
    await runAo(["save", file], NO_RENDERER);
    expect(saved(file, ["A2", "B2", "C2"])).toEqual(["Taper", "22", "=B2+5 → 27"]);
  });

  it.each([
    ["a column inserted", (t: string) => `${t.trimEnd()}\ninsert 1 column after A · header "Lot"\n`, ["A3", "C3", "D3"], "3 | Taper |  | 20 | =F(1)"],
    ["a column inserted and a row above", (t: string) => `${t.trimEnd()}\ninsert 1 column after A · header "Lot"\ninsert 1 row after 2\n`, ["A4", "C4", "D4"], "4 | Taper |  | 20 | =F(1)"],
    ["a column deleted", (t: string) => `${t.trimEnd()}\ndelete column A\n`, ["A3", "B3"], "3 | 20 | =F(1)"],
  ])("keeps each cell of a row line in its own column: %s", async (_, shape, cells, kept) => {
    const file = await book(true);
    edit(file, (t) => shape(t.replace("3 | Taper | 20 | =B3+5 → 25", "3 | Taper | 20 | =F(1)")));
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(1);
    expect(readFileSync(sheetPath(file), "utf8").split("\n")).toContain(kept);
    edit(file, (t) => t.replace("=F(1)", "26"));
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
    expect(saved(file, cells)).toEqual(["Taper", "20", "26"].slice(-cells.length));
  });

  it("moves a kept row line's formula down with a row inserted above it", async () => {
    const file = await book(true);
    edit(file, (t) =>
      t
        .replace(/\n3 \| Taper \| 20 \|/u, "\n3 | Taper | 2026-13-40 |")
        .replace(/(\n2 \| Wick[^\n]*\n)/u, "$1+ | Snuff | 5\n"),
    );
    await runAo(["save", file], NO_RENDERER);
    expect(saved(file, ["A3", "A4", "C4"])).toEqual(["Snuff", "Taper", "=B4+5 → 25"]);
    expect(rowLine(file, "Taper")).toBe("4 | Taper | 2026-13-40 | =B4+5");
    await runAo(["save", file], NO_RENDERER);
    expect(saved(file, ["A4", "B4", "C4"])).toEqual(["Taper", "20", "=B4+5 → 25"]);
  });

  it("keeps a refused line that empties a cell, beside a line the save writes", async () => {
    const file = await book();
    const format = join(`${file}.ao`, "format.md");
    writeFileSync(format, `${readFileSync(format, "utf8")}## Sheet1\nA1:C4: table Bins\n`);
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
    edit(file, (t) => t.replace("1 | Name | Qty |", "1 | Name |  |").replace("| Wick | 10 |", "| Wick | 12 |"));
    const text = (await runAo(["save", file], NO_RENDERER)).text;
    expect(text).toMatch(/B1 Qty → \(empty\): not written, since Sheet1!B1 heads a column of table Bins, which always has a name/u);
    expect(saved(file, ["B1", "B2"])).toEqual(["Qty", "12"]);
    expect(readFileSync(sheetPath(file), "utf8")).toContain("\n1 | Name |  | Figure\n");
  });
});
