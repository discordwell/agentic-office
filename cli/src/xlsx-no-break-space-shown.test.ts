// A no-break space (U+00A0) in a workbook's folder is ⍽, as in a document's and a deck's, so that words quoted from a
// cell are the words its file holds: in cells, headers, formulas and notes. A save takes the sign and the character
// alike, writes the character, and never the sign. A sheet full of them, as an export is, shows those between words as
// plain spaces and says so, but where two cells differ by nothing else.
import { readdirSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, packageParts, partXml } from "@agentic-office/service/core/opc";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const NBSP = "\u00a0";

const sheetFile = (file: string, sheet: string): string => join(`${file}.ao`, "sheets", `${sheet}.md`);
const linesOf = (file: string, sheet: string): string[] => readFileSync(sheetFile(file, sheet), "utf8").split("\n");

async function opened(sheets: readonly XSheet[]): Promise<{ readonly file: string; readonly text: string }> {
  const file = bookFile("Berths.xlsx", sheets);
  const r = await runAo(["open", file], NO_RENDERER);
  expect(r.exit).toBe(0);
  return { file, text: r.text };
}

/** The save of the sheet's file with `from` made `to`; its receipt. */
async function saved(file: string, sheet: string, from: string, to: string): Promise<string> {
  const text = readFileSync(sheetFile(file, sheet), "utf8");
  expect(text).toContain(from);
  writeFileSync(sheetFile(file, sheet), text.replace(from, () => to));
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(0);
  return r.text;
}

/** The words or the formula each cell of the first sheet holds in the file. */
function held(file: string, ...cells: readonly string[]): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  return cells.map((a) => {
    const i = m.model.sheets[0]?.cells.get(Number(a.slice(1)), a.charCodeAt(0) - 64)?.input;
    return i?.kind === "text" ? i.s : i?.kind === "formula" ? i.text : String(i?.kind);
  });
}

/** The names of the file's parts that hold the sign. */
function withSign(file: string): string[] {
  const o = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!o.ok) throw new Error(o.refusal.detail);
  return packageParts(o.doc).flatMap(({ name }) => {
    const read = partXml(o.doc, name);
    return read?.ok === true && read.xml.text.includes("⍽") ? [String(name)] : [];
  });
}

/** Sheet "Berths": a header, a berth and a formula that each hold one no-break space, and a note with one. */
function berths(): XSheet {
  const s = new XSheet("Berths");
  s.line(1, 1, [{ v: "Berth" }, { v: `Depth${NBSP}m` }, { v: "Keeper" }]);
  s.line(2, 1, [{ v: `Pier${NBSP}4 north side` }, { v: 3 }, { v: "Quince" }]);
  s.line(3, 1, [{ v: "Pier 5 north side" }, { v: 4 }, { v: "Medlar" }]);
  s.line(4, 1, [{ v: "Pier 6 north side" }, { v: 5 }, { v: "Damson" }]);
  s.put(6, 1, { f: `SUBSTITUTE(A2,"${NBSP}"," ")`, v: "Pier 4 north side" });
  s.notes.push({ ref: "C2", author: "Quince", text: `Ask at Quay${NBSP}2 first` });
  return s;
}

describe("a no-break space in a workbook's folder", () => {
  it("is ⍽ in a cell, a header, a formula and a note, in the files and in what open prints", async () => {
    const { file, text } = await opened([berths()]);
    const lines = linesOf(file, "Berths");
    expect(lines).toContain("1 | Berth | Depth⍽m | Keeper");
    expect(lines).toContain("2 | Pier⍽4 north side | 3 | Quince");
    expect(lines).toContain("  note on C2 by Quince: Ask at Quay⍽2 first");
    expect(lines).toContain('A6: =SUBSTITUTE(A2,"⍽"," ") → Pier 4 north side');
    for (const f of readdirSync(join(`${file}.ao`, "sheets"))) expect(linesOf(file, f.slice(0, -3)).join()).not.toContain(NBSP);
    expect(text).toContain("Pier⍽4 north side");
    expect(text).not.toContain(NBSP);
  });

  it("is written as the character where a line, a note and a formula with the sign are changed", async () => {
    const { file } = await opened([berths()]);
    const said = await saved(file, "Berths", "Pier⍽4 north side", "Pier⍽4 south side");
    expect(said).toContain("Pier⍽4 south side");
    expect(said).not.toContain(NBSP);
    await saved(file, "Berths", "Quay⍽2 first", "Quay⍽3 first");
    await saved(file, "Berths", '"⍽"," ")', '"⍽","-")');
    expect(held(file, "A2", "A6")).toEqual([`Pier${NBSP}4 south side`, `=SUBSTITUTE(A2,"${NBSP}","-")`]);
    expect(linesOf(file, "Berths")).toContain("  note on C2 by Quince: Ask at Quay⍽3 first");
    expect(withSign(file)).toEqual([]);
  });

  it("is taken as the character too, and is no change where it stands for the sign", async () => {
    const { file } = await opened([berths()]);
    await saved(file, "Berths", "Pier 5 north side", `Pier${NBSP}5 north side`);
    expect(held(file, "A3")).toEqual([`Pier${NBSP}5 north side`]);
    expect(linesOf(file, "Berths")).toContain("3 | Pier⍽5 north side | 4 | Medlar");
    expect(await saved(file, "Berths", "Pier⍽4", `Pier${NBSP}4`)).toMatch(/^Nothing written: /u);
  });

  it("stands apart from the sign itself where a cell holds it", async () => {
    const s = berths();
    s.put(4, 3, { v: "the sign ⍽, and \\⍽" });
    const { file } = await opened([s]);
    await saved(file, "Berths", "the sign \\⍽, and \\\\\\⍽", "a sign \\⍽, and \\\\\\⍽");
    expect(held(file, "C4")).toEqual(["a sign ⍽, and \\⍽"]);
  });
});

describe("a sheet full of no-break spaces", () => {
  /** 150 rows of two texts whose every space is a no-break one, a plain twin of the second row's, and an end space. */
  function crowded(): XSheet {
    const s = new XSheet("Export");
    s.line(1, 1, [{ v: "Lot" }, { v: "Goods" }, { v: "Crates" }]);
    for (let r = 2; r <= 151; r++)
      s.line(r, 1, [{ v: `Lot${NBSP}number${NBSP}${r}` }, { v: `Dried${NBSP}quince${NBSP}${r}` }, { v: r }]);
    s.line(152, 1, [{ v: "Lot number 3" }, { v: `Whole medlar${NBSP}` }, { v: 1 }]);
    return s;
  }

  it("shows those between words as plain spaces, says so once, and keeps the sign where it tells two texts apart", async () => {
    const { file } = await opened([crowded()]);
    const lines = linesOf(file, "Export");
    expect(lines.filter((l) => l.startsWith("# 598 no-break spaces between words show here as plain ones"))).toHaveLength(1);
    expect(lines).toContain("9 | Lot number 9 | Dried quince 9 | 9");
    expect(lines).toContain("3 | Lot⍽number⍽3 | Dried quince 3 | 3");
    expect(lines).toContain("152 | Lot number 3 | 'Whole medlar⍽ | 1");
  });

  it("keeps them in the cells an edit leaves alone, on its own row too, and takes a cell written anew as typed", async () => {
    const { file } = await opened([crowded()]);
    await saved(file, "Export", "9 | Lot number 9 | Dried quince 9 | 9", "9 | Lot number 9 | Dried medlar 9 | 9");
    expect(held(file, "A9", "B9", "A10")).toEqual([`Lot${NBSP}number${NBSP}9`, "Dried medlar 9", `Lot${NBSP}number${NBSP}10`]);
    await saved(file, "Export", "Dried quince 10", "Dried⍽damson 10");
    expect(held(file, "B10")).toEqual([`Dried${NBSP}damson 10`]);
    expect(withSign(file)).toEqual([]);
  });
});
