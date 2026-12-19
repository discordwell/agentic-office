// A function of one value handed a table's column, or a name of a range, inside SUMPRODUCT: Excel works it out cell
// by cell, while the engine reads one cell of it, so the value it works out is not stored. The cell holds its formula
// with no stored value, as one over a plain range does, and the receipt names it; a form the engine works out right
// keeps its value. Each result is read from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import {
  DEFAULT_LIMITS,
  openPackage,
  partXml,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "./xlsx/layout.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const BOOK = "/xl/workbook.xml" as PartName;

/** Six visits: the day as a number, the rooms seen and the pastimes, each list ending in ";". */
const VISITS: readonly (readonly [number, string, string])[] = [
  [1, "attic;cellar;", "kite;chess;"],
  [2, "cellar;", "chess;"],
  [2, "attic;", "kite;"],
  [3, "porch;", "kite;drums;"],
  [4, "attic;porch;", "drums;"],
  [5, "cellar;porch;", "kite;"],
];

const sheetPath = (file: string): string => join(`${file}.ao`, "sheets/Sheet1.md");

/**
 * Table Visits on A1:C7 (When, Rooms, Pastimes), and the name Chores for C2:C7 written into the workbook as Excel
 * writes one; opened anew.
 */
async function book(): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Visits.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const rows = VISITS.flatMap(([day, rooms, pastimes], k) => [
    `A${k + 2}: ${day}`,
    `B${k + 2}: ${rooms}`,
    `C${k + 2}: ${pastimes}`,
  ]);
  writeFileSync(sheetPath(file), `A1: When\nB1: Rooms\nC1: Pastimes\n${rows.join("\n")}\n`);
  const format = join(`${file}.ao`, "format.md");
  writeFileSync(format, `${readFileSync(format, "utf8")}## Sheet1\nA1:C7: table Visits\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  expect((await runAo(["close", file], NO_RENDERER)).exit).toBe(0);
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error("the workbook does not open");
  const xml = partXml(opened.doc, BOOK);
  const was = xml?.ok === true ? xml.xml.text : "";
  const name = '<definedNames><definedName name="Chores">Sheet1!$C$2:$C$7</definedName></definedNames>';
  const text = was.replace("</sheets>", `</sheets>${name}`);
  expect(text).not.toBe(was);
  const r = replaceParts(opened.doc, [{ part: BOOK, text }]);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
  await runAo(["open", file], NO_RENDERER);
  return file;
}

/** Each of `cells` of the saved sheet: its formula as stored, then its stored value, or "none". */
function stored(file: string, cells: readonly string[]): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return cells.map((at) => {
    const [, col = "A", row = "0"] = /^([A-Z])(\d+)$/u.exec(at) ?? [];
    const c = s?.cells.get(Number(row), col.charCodeAt(0) - 64);
    const v = c?.cached;
    const shown = v == null ? "none" : v.kind === "number" ? String(v.n) : v.kind;
    return `=${c?.formula?.stored ?? ""} → ${shown}`;
  });
}

describe("SEARCH of a table's column inside SUMPRODUCT", () => {
  it("is stored with no value and named in the receipt, as over a plain range", async () => {
    const file = await book();
    const lines = [
      'F2: =SUMPRODUCT(--ISNUMBER(SEARCH("kite",Visits[Pastimes])))',
      'F3: =SUMPRODUCT((Visits[When]>=2)*ISNUMBER(SEARCH("kite",Visits[Pastimes])))',
      'F4: =SUMPRODUCT(--ISNUMBER(SEARCH("kite",C2:C7)))',
      "F5: =SUMPRODUCT(LEN(Visits[Rooms]))",
      "F6: =SUMPRODUCT(--(Visits[When]>=2))",
    ];
    writeFileSync(sheetPath(file), `${readFileSync(sheetPath(file), "utf8")}${lines.join("\n")}\n`);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(saved.text).toMatch(/4 formula cells hold no stored value now: Sheet1!F2:F5 \(/u);
    expect(saved.text).toMatch(/SEARCH of cells of a range inside SUMPRODUCT, which IronCalc works out as one value/u);
    expect(stored(file, ["F2", "F3", "F4", "F5", "F6"])).toEqual([
      '=SUMPRODUCT(--ISNUMBER(SEARCH("kite",Visits[Pastimes]))) → none',
      '=SUMPRODUCT((Visits[When]>=2)*ISNUMBER(SEARCH("kite",Visits[Pastimes]))) → none',
      '=SUMPRODUCT(--ISNUMBER(SEARCH("kite",C2:C7))) → none',
      "=SUMPRODUCT(LEN(Visits[Rooms])) → none",
      "=SUMPRODUCT(--(Visits[When]>=2)) → 5",
    ]);
  });

  it("is stored with no value through a name of a range too, and not through a row's own cell", async () => {
    const file = await book();
    const lines = [
      'F2: =SUMPRODUCT(--ISNUMBER(SEARCH("kite",Chores)))',
      'F3: =SUMPRODUCT(--ISNUMBER(SEARCH("kite",C4)))',
    ];
    writeFileSync(sheetPath(file), `${readFileSync(sheetPath(file), "utf8")}${lines.join("\n")}\n`);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(saved.text).toMatch(/1 formula cell holds no stored value now: Sheet1!F2 \(/u);
    expect(stored(file, ["F2", "F3"])).toEqual([
      '=SUMPRODUCT(--ISNUMBER(SEARCH("kite",Chores))) → none',
      '=SUMPRODUCT(--ISNUMBER(SEARCH("kite",C4))) → 1',
    ]);
  });

  it("is named with a form the engine works out, COUNTIFS or SUMIFS with *word*, which keeps its value", async () => {
    const file = await book();
    const lines = [
      'F2: =SUMPRODUCT((Visits[When]>=2)*ISNUMBER(SEARCH("kite",Visits[Pastimes])))',
      'F3: =COUNTIFS(Visits[When],">=2",Visits[Pastimes],"*kite*")',
      'F4: =SUMIFS(Visits[When],Visits[Pastimes],"*kite*")',
      'F5: =COUNTIFS(C2:C7,"*kite*")',
    ];
    writeFileSync(sheetPath(file), `${readFileSync(sheetPath(file), "utf8")}${lines.join("\n")}\n`);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(saved.text).toContain(
      'to count the rows whose text holds a word, or sum a column over them, write COUNTIFS or SUMIFS with the criterion "*word*"',
    );
    expect(stored(file, ["F3", "F4", "F5"])).toEqual([
      '=COUNTIFS(Visits[When],">=2",Visits[Pastimes],"*kite*") → 3',
      '=SUMIFS(Visits[When],Visits[Pastimes],"*kite*") → 11',
      '=COUNTIFS(C2:C7,"*kite*") → 4',
    ]);
  });
});
