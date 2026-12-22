// A table of the workbook given a larger range on its line of format.md: the new columns have their headings' names in
// the table, and its filter buttons run on over them.
import { appendFileSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "./xlsx/layout.ts";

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
function tablePart(file: string): string {
  const o = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!o.ok) throw new Error("the saved file does not open");
  const x = partXml(o.doc, "/xl/tables/table1.xml" as PartName);
  return x?.ok === true ? x.xml.text : "";
}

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
