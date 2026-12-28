// ao open of a workbook changed outside ao while its folder was open: each formula the change left with a stale
// result is worked out again and written, the open names each, and a later save that reaches one gives it its
// value. A change that worked its formulas out itself is laid out as it is.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const sheetText = (file: string): string =>
  readFileSync(join(`${file}.ao`, "sheets", "Data.md"), "utf8");

/** Sheet "Data": B2 and 50 summed in B4, and B4 doubled in B5, with the stored results given. */
function data(b2: number, total: number): XSheet {
  const s = new XSheet("Data");
  s.line(1, 1, [{ v: "Item" }, { v: "Amount" }]);
  s.line(2, 1, [{ v: "Rent" }, { v: b2 }]);
  s.line(3, 1, [{ v: "Fuel" }, { v: 50 }]);
  s.line(4, 1, [{ v: "Total" }, { f: "SUM(B2:B3)", v: total }]);
  s.line(5, 1, [{ v: "Twice" }, { f: "B4*2", v: total * 2 }]);
  return s;
}

const bytesOf = (b2: number, total: number): Uint8Array =>
  writeXlsx({ title: "Data.xlsx", sheets: [data(b2, total)], names: [], date1904: false });

/** The stored result of each formula cell of the saved file, by its address. */
function stored(file: string): Record<string, unknown> {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return Object.fromEntries(
    [4, 5].map((row) => {
      const c = s?.cells.get(row, 2);
      return [`B${row}`, c?.cached?.kind === "number" ? c.cached.n : (c?.cached ?? null)];
    }),
  );
}

/** The book opened, then written over by a change outside ao: B2 120, with the totals `total` stores. */
async function changedOutside(total: number): Promise<string> {
  const file = bookFile("Data.xlsx", [data(100, 150)]);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  writeFileSync(file, bytesOf(120, total));
  return file;
}

describe("ao open of a workbook changed outside ao", () => {
  it("works out again each formula the change left stale, writes it and names it", async () => {
    const file = await changedOutside(150);
    const open = await runAo(["open", file], NO_RENDERER);
    expect(open.exit).toBe(0);
    expect(open.text).toMatch(/Data!B4 150 → 170/u);
    expect(open.text).toMatch(/Data!B5 300 → 340/u);
    expect(stored(file)).toEqual({ B4: 170, B5: 340 });
    expect(sheetText(file)).toMatch(/=SUM\(B2:B3\) → 170/u);
  });

  it("leaves a later save that reaches such a formula with its value", async () => {
    const file = await changedOutside(150);
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    const path = join(`${file}.ao`, "sheets", "Data.md");
    const was = readFileSync(path, "utf8");
    const now = was
      .replace(/^(\S*2 \| Rent \| )120\b/mu, "$1130")
      .replace(/^B2: 120$/mu, "B2: 130");
    expect(now).not.toBe(was);
    writeFileSync(path, now);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(saved.text).not.toMatch(/no stored value/u);
    expect(stored(file)).toEqual({ B4: 180, B5: 360 });
  });

  it("writes nothing when the change worked its formulas out itself", async () => {
    const file = await changedOutside(170);
    const before = readFileSync(file);
    const open = await runAo(["open", file], NO_RENDERER);
    expect(open.exit).toBe(0);
    expect(open.text).not.toMatch(/worked out again/u);
    expect(readFileSync(file).equals(before)).toBe(true);
  });
});
