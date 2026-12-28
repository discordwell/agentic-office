// A table of the workbook made wider: by its line of format.md given a larger range, or by a column typed right beside
// it, heading and cells, which Excel's own table takes in too. The new column has its heading's name in the table, so a
// formula can name it, and the filter buttons run on over it.
import { appendFileSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const save = (file: string) => runAo(["save", file], NO_RENDERER);
const at = (file: string, path: string): string => join(`${file}.ao`, path);
const type = (file: string, ...lines: readonly string[]): void =>
  appendFileSync(at(file, "sheets/Winder.md"), `${lines.join("\n")}\n`);

/** Winder.xlsx with the table Spools on A1:C4: Skein, Reels and Twist. */
async function spools(): Promise<string> {
  const s = new XSheet("Winder");
  s.line(1, 1, ["Skein", "Reels", "Twist"].map((v) => ({ v })));
  [["Flax", 4], ["Hemp", 7], ["Jute", 2]].forEach(([skein, reels], k) =>
    s.line(k + 2, 1, [{ v: skein ?? "" }, { v: reels ?? 0 }, { v: k + 1 }]),
  );
  const file = bookFile("Winder.xlsx", [s]);
  await runAo(["open", file], NO_RENDERER);
  appendFileSync(at(file, "format.md"), "\nA1:C4: table Spools\n");
  const made = await save(file);
  expect(made.exit, made.text).toBe(0);
  return file;
}
function model(file: string) {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  return m.model;
}
/** Each table by its name, its range's last row and column, and its columns. */
const tables = (file: string): string[] =>
  model(file).sheets.flatMap((s) =>
    s.tables.map((t) => `${t.name} ${t.range.bottom}x${t.range.right}: ${t.columns.map((c) => c.name).join(", ")}`),
  );
const shown = (file: string, row: number, col: number): unknown => model(file).sheets[0]?.cells.get(row, col)?.cached;
function tablePart(file: string): string {
  const o = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!o.ok) throw new Error("the saved file does not open");
  const x = partXml(o.doc, "/xl/tables/table1.xml" as PartName);
  return x?.ok === true ? x.xml.text : "";
}

describe("a column typed right beside a table", () => {
  it("is a column of the table, by the name of its heading, under its filter buttons", async () => {
    const file = await spools();
    type(file, "D1: Weight", "D2: 12", "D3: 15", "D4: 9");
    const saved = await save(file);
    expect(saved.exit, saved.text).toBe(0);
    expect(tables(file)).toEqual(["Spools 4x4: Skein, Reels, Twist, Weight"]);
    expect(tablePart(file)).toContain('<autoFilter ref="A1:D4"');
    expect(tablePart(file)).toMatch(/<tableColumns count="4">.*<tableColumn id="4" name="Weight"\/><\/tableColumns>/u);
    expect(saved.text).toContain("Spools");
    expect(readFileSync(at(file, "format.md"), "utf8")).toMatch(/^A1:D4: table Spools$/mu);
  });

  it("may be a formula by the table's names, and its cells may name one another", async () => {
    const file = await spools();
    type(file, "D1: Turns", "D2:D4: =[@Reels]*[@Twist]", "E1: Doubled", "E2:E4: =[@Turns]*2");
    const saved = await save(file);
    expect(saved.exit, saved.text).toBe(0);
    expect(tables(file)).toEqual(["Spools 4x5: Skein, Reels, Twist, Turns, Doubled"]);
    expect([2, 3, 4].map((r) => JSON.stringify(shown(file, r, 5)))).toEqual(
      [8, 28, 12].map((v) => expect.stringContaining(String(v))),
    );
    expect(tablePart(file)).toContain("<calculatedColumnFormula>");
  });

  it("may be headed by a year, which is text in a table's heading", async () => {
    const file = await spools();
    type(file, "D1: 2027", "D2: 12", "D3: 15", "D4: 9");
    const saved = await save(file);
    expect(saved.exit, saved.text).toBe(0);
    expect(tables(file)).toEqual(["Spools 4x4: Skein, Reels, Twist, 2027"]);
    expect(shown(file, 1, 4)).toEqual({ kind: "text", s: "2027" });
  });

  it("stays out of it with a column between, with no heading, or under a heading the table has", async () => {
    for (const lines of [
      ["E1: Weight", "E2: 12"],
      ["D2: 12", "D3: 15"],
      ["D1: reels", "D2: 12"],
    ]) {
      const file = await spools();
      type(file, ...lines);
      const saved = await save(file);
      expect(saved.exit, saved.text).toBe(0);
      expect(tables(file)).toEqual(["Spools 4x3: Skein, Reels, Twist"]);
    }
  });
});

describe("a table's line of format.md given a larger range", () => {
  const widen = (file: string, line: string): void => {
    const looks = readFileSync(at(file, "format.md"), "utf8");
    expect(looks).toMatch(/^A1:C\d: table Spools$/mu);
    writeFileSync(at(file, "format.md"), looks.replace(/^A1:C\d: table Spools$/mu, line));
  };

  it("grows the table over columns and rows that stand beside it", async () => {
    const file = await spools();
    type(file, "F1: Apart", "A5: Ramie", "B5: 5", "C5: 4");
    expect((await save(file)).exit).toBe(0);
    type(file, "D1: Weight", "E1: Dyed", "D2: 12");
    widen(file, "A1:F5: table Spools");
    const saved = await save(file);
    expect(saved.exit, saved.text).toBe(0);
    expect(tables(file)).toEqual(["Spools 5x6: Skein, Reels, Twist, Weight, Dyed, Apart"]);
    expect(tablePart(file)).toContain('<autoFilter ref="A1:F5"');
    expect(saved.text).toContain("the table Spools on Winder!A1:C5 now covers A1:F5");
  });

  it("is refused with the reason where a heading is missing", async () => {
    const file = await spools();
    widen(file, "A1:D4: table Spools");
    const saved = await save(file);
    expect(saved.exit).not.toBe(0);
    expect(saved.text).toContain("cannot grow to A1:D4: the header cell D1 is empty");
    expect(tables(file)).toEqual(["Spools 4x3: Skein, Reels, Twist"]);
  });
});
