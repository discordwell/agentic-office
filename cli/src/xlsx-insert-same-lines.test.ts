// The lines right under an `insert` line fill the rows it adds for as long as they name those rows and no cell twice,
// though some say word for word what the folder showed at that address: the folder's own lines for the row the insert
// moves come further down, and stay that row's. A line the save does not write is kept where the save left its cell.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { cellText } from "@agentic-office/service/ao/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const DAY = { numFmt: "yyyy-mm-dd" };
const chores = (file: string): string => join(`${file}.ao`, "sheets/Chores.md");

/**
 * Sheet "Chores": a ditch's chores under a title and no header row, so the folder prints them a cell a line: each with
 * its bed, hand, state, begin and end, and its days worked out.
 */
function ditchChores(): XSheet {
  const s = new XSheet("Chores");
  s.line(1, 1, [{ v: "Chores along the ditch" }]);
  const rows: [string, string, string, string, number | string, number | string][] = [
    ["8.1", "Dig trenches", "North bed", "Tamsk", 48337, 48338],
    ["8.2", "Lay pipes", "South bed", "Morrow", 48339, 48341],
    ["8.3", "Fill trenches", "South bed", "Tamsk", "G3+1", "F4+1"],
    ["8.4", "Plant hedges", "North bed", "Morrow", 48349, 48349],
  ];
  rows.forEach(([ref, chore, bed, hand, begin, end], k) => {
    const r = k + 2;
    const day = (x: number | string, v: number) =>
      typeof x === "number" ? { v: x, s: DAY } : { f: x, v };
    s.line(r, 1, [
      { v: ref },
      { v: chore },
      { v: bed },
      { v: hand },
      { v: "Open" },
      day(begin, 48342),
      day(end, 48343),
      { f: `G${r}-F${r}+1`, v: 2 },
    ]);
  });
  return s;
}

/** Every cell of the saved file's sheet that holds something, from row 3 down: a formula as written, else what it shows. */
function cellsOf(file: string): Record<string, string> {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  const out: Record<string, string> = {};
  for (const row of s?.cells.rowNumbers() ?? [])
    for (const c of row < 3 ? [] : (s?.cells.row(row) ?? [])) {
      const text = c.formula === null ? cellText(c, m.model) : `=${c.formula.stored}`;
      if (text !== "") out[`${String.fromCharCode(64 + c.at.col)}${row}`] = text;
    }
  return out;
}

/** The new chore's lines under `insert 1 row after 3`: its bed and its state are the old row 4's, word for word. */
const NEW_ROW = [
  "insert 1 row after 3",
  "A4: '8.2a",
  "B4: Test joints",
  "C4: South bed",
  "D4: Zorrel",
  "E4: Open",
  "F4: 2032-05-08",
  "G4: 2032-05-08",
];

/** The workbook opened, its sheet file with the new chore's lines right under G3's line, and `edit` made after. */
async function opened(edit: (text: string) => string = (t) => t): Promise<string> {
  const file = bookFile("Ditch.xlsx", [ditchChores()]);
  await runAo(["open", file], NO_RENDERER);
  const text = readFileSync(chores(file), "utf8");
  expect(text).toContain("\nG3: 2032-05-07\nA4: '8.3\n");
  expect(text).toContain("\nC4: South bed\n");
  writeFileSync(chores(file), edit(text.replace("\nG3: 2032-05-07\n", `\nG3: 2032-05-07\n${NEW_ROW.join("\n")}\n`)));
  return file;
}

const MOVED = {
  A3: "'8.2",
  B3: "Lay pipes",
  C3: "South bed",
  D3: "Morrow",
  E3: "Open",
  F3: "2032-05-05",
  G3: "2032-05-07",
  H3: "=G3-F3+1",
  A4: "8.2a",
  B4: "Test joints",
  C4: "South bed",
  D4: "Zorrel",
  E4: "Open",
  F4: "2032-05-08",
  G4: "2032-05-08",
  H4: "=G4-F4+1",
  A5: "'8.3",
  B5: "Fill trenches",
  C5: "South bed",
  D5: "Tamsk",
  E5: "Open",
  F5: "=G3+1",
  G5: "=F5+1",
  H5: "=G5-F5+1",
  A6: "'8.4",
  B6: "Plant hedges",
  C6: "North bed",
  D6: "Morrow",
  E6: "Open",
  F6: "2032-05-15",
  G6: "2032-05-15",
  H6: "=G6-F6+1",
};

describe("a new row's lines that say what the folder showed at their address", () => {
  it("fill the new row, and the old row moves whole", async () => {
    const file = await opened();
    const saved = await runAo(["save", file], NO_RENDERER);
    expect({ exit: saved.exit, cells: cellsOf(file) }).toEqual({ exit: 0, cells: MOVED });
    expect(saved.text).toContain("C4 (new row) → South bed");
    expect(saved.text).toContain("E4 (new row) → Open");
  });

  it("leave nothing for the next save to write", async () => {
    const file = await opened();
    await runAo(["save", file], NO_RENDERER);
    const again = await runAo(["save", file], NO_RENDERER);
    expect({ exit: again.exit, cells: cellsOf(file) }).toEqual({ exit: 0, cells: MOVED });
    expect(again.text).toContain("Nothing to save");
  });
});

describe("a line below an insert that the save does not write", () => {
  it("is kept at the address its cell moved to, and a later save writes that cell", async () => {
    const file = await opened((t) => t.replace("\nF5: 2032-05-15\n", "\nF5: 2032-02-30\n"));
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.text).toContain("F5: 2032-02-30");
    const kept = readFileSync(chores(file), "utf8");
    expect(kept).toContain("\nF6: 2032-02-30\n");
    expect(kept).not.toContain("F5: 2032-02-30");
    writeFileSync(chores(file), kept.replace("F6: 2032-02-30", "F6: 2032-02-28"));
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
    expect(cellsOf(file)).toEqual({ ...MOVED, F6: "2032-02-28" });
  });
});
