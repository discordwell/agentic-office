// A heading of a table typed over renames its column, as in Excel: in the table's own part and in every formula that
// names it, on any sheet, in a name, a colour rule and the table's own columns. A column put in a table comes as
// "Column1", so its heading is written the same way. A heading is text, and no other column's.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/**
 * Table Stays on sheet Kennel, A1:D5: Dog, Nights, Rate and Cost = Nights × Rate, 2 × 30 to 5 × 45, with a colour rule
 * and a name that read it by its columns; sheet Sums reads it in A1 and A2.
 */
function kennel(): string {
  const s = new XSheet("Kennel");
  s.line(1, 1, [{ v: "Dog" }, { v: "Nights" }, { v: "Rate" }, { v: "Cost" }]);
  const cost = "Stays[[#This Row],[Nights]]*Stays[[#This Row],[Rate]]";
  ["Biscuit", "Rolo", "Fudge", "Pickle"].forEach((dog, k) => {
    s.line(k + 2, 1, [{ v: dog }, { v: k + 2 }, { v: 30 + k * 5 }]);
    s.put(k + 2, 4, { f: cost, v: (k + 2) * (30 + k * 5) });
  });
  const columns = [{ name: "Dog" }, { name: "Nights" }, { name: "Rate" }, { name: "Cost", calculated: cost }];
  s.tables.push({ name: "Stays", ref: "A1:D5", totals: false, columns });
  const sums = new XSheet("Sums");
  sums.put(1, 1, { f: "SUM(Stays[Rate])", v: 150 });
  sums.put(2, 1, { f: "SUM(Stays[Nights])", v: 14 });
  const names = [{ name: "Rates", formula: "Stays[Rate]" }];
  return written("Kennel.xlsx", writeXlsx({ title: "Kennel", sheets: [s, sums], names, date1904: false }));
}

const part = (file: string, name: string): string => {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  const xml = opened.ok ? partXml(opened.doc, name as PartName) : undefined;
  return xml?.ok === true ? xml.xml.text : "";
};
const columns = (file: string): string[] =>
  [...part(file, "/xl/tables/table1.xml").matchAll(/<tableColumn [^>]*\bname="([^"]*)"/gu)].map((m) => m[1] ?? "");

/** A cell's formula as the file holds it, and its value: "SUM(Stays[Rate]) 150". */
function cell(file: string, sheet: string, row: number, col: number): string {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const c = m.model.sheets.find((s) => s.name === sheet)?.cells.get(row, col);
  const value = c?.cached?.kind === "number" ? String(c.cached.n) : c?.cached?.kind === "text" ? c.cached.s : "none";
  return c?.formula == null ? value : `${c.formula.stored} ${value}`;
}

/** The book opened, or opened before, its sheets' files edited and saved. */
async function saved(file: string, edits: Readonly<Record<string, (text: string) => string>>): Promise<{ exit: number; text: string }> {
  await runAo(["open", file], NO_RENDERER);
  for (const [name, edit] of Object.entries(edits)) {
    const at = join(`${file}.ao`, `sheets/${name}.md`);
    writeFileSync(at, edit(readFileSync(at, "utf8")));
  }
  return runAo(["save", file], NO_RENDERER);
}
const heading = (from: string, to: string) => (t: string): string => t.replace(/^1 \|.*$/mu, (l) => l.replace(from, to));

describe("a heading of a table typed over", () => {
  it("renames the column in the table and in every formula that names it", async () => {
    const file = kennel();
    const r = await saved(file, { Kennel: heading("Rate", "Rate a night") });
    expect(r.exit, r.text).toBe(0);
    expect(columns(file)).toEqual(["Dog", "Nights", "Rate a night", "Cost"]);
    const cost = "Stays[[#This Row],[Nights]]*Stays[[#This Row],[Rate a night]]";
    expect([cell(file, "Kennel", 1, 3), cell(file, "Kennel", 5, 4)]).toEqual(["Rate a night", `${cost} 225`]);
    expect([cell(file, "Sums", 1, 1), cell(file, "Sums", 2, 1)]).toEqual(["SUM(Stays[Rate a night]) 150", "SUM(Stays[Nights]) 14"]);
    expect(part(file, "/xl/tables/table1.xml")).toContain(`<calculatedColumnFormula>${cost}</calculatedColumnFormula>`);
    expect(part(file, "/xl/workbook.xml")).toContain(">Stays[Rate a night]</definedName>");
    expect(r.text).toContain('table Stays: its column "Rate" is now "Rate a night", and 5 formulas from Kennel!D2 on name it so');
  });

  it("may trade its name with another's, a formula of the same save reading the names as they are then", async () => {
    const file = kennel();
    const swap = (t: string): string => heading("Nights | Rate", "Rate | Nights")(t);
    const r = await saved(file, { Kennel: swap, Sums: (t) => `${t.trimEnd()}\nA3: =MAX(Stays[Rate])\n` });
    expect(r.exit, r.text).toBe(0);
    expect(columns(file)).toEqual(["Dog", "Rate", "Nights", "Cost"]);
    expect([1, 2, 3].map((row) => cell(file, "Sums", row, 1))).toEqual([
      "SUM(Stays[Nights]) 150",
      "SUM(Stays[Rate]) 14",
      "MAX(Stays[Rate]) 5",
    ]);
  });

  it("is given to a column put in the table, with a formula that reads it by that name", async () => {
    const file = kennel();
    const put = await saved(file, { Kennel: (t) => t.replace(/\n/u, "\ninsert 1 column after B\n") });
    expect(put.text).toContain('Kennel!C1: the new column of table Stays is headed "Column1", as nothing named it: write its heading there');
    expect(columns(file)).toEqual(["Dog", "Nights", "Column1", "Rate", "Cost"]);
    const r = await saved(file, {
      Kennel: (t) => `${heading("Column1", "Walks")(t).trimEnd()}\nC2: 3\nC3: 4\n`,
      Sums: (t) => `${t.trimEnd()}\nA3: =SUM(Stays[Walks])\n`,
    });
    expect(r.exit, r.text).toBe(0);
    expect(r.text).not.toContain("is headed");
    expect(columns(file)).toEqual(["Dog", "Nights", "Walks", "Rate", "Cost"]);
    expect(cell(file, "Sums", 3, 1)).toBe("SUM(Stays[Walks]) 7");
  });

  it("is text where a year is typed", async () => {
    const file = kennel();
    const r = await saved(file, { Kennel: heading("Rate", "2027") });
    expect(r.exit, r.text).toBe(0);
    expect(columns(file)).toEqual(["Dog", "Nights", "2027", "Cost"]);
    expect([cell(file, "Kennel", 1, 3), cell(file, "Sums", 1, 1)]).toEqual(["2027", "SUM(Stays[2027]) 150"]);
  });

  it.each([
    ["cost", 'table Stays already has a column "cost"'],
    ["=B2", "Kennel!C1 heads a column of table Stays and gives it its name, which is text: a leading ' keeps it as text"],
    ["", "Kennel!C1 heads a column of table Stays, which always has a name; write its new one"],
  ])("is no other column's, no formula and never empty: %j", async (typed, why) => {
    const file = kennel();
    const r = await saved(file, { Kennel: heading("Rate", typed) });
    expect(r.exit).toBe(1);
    expect(r.text).toContain(why);
    expect(columns(file)).toEqual(["Dog", "Nights", "Rate", "Cost"]);
  });
});
