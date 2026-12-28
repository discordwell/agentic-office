// Lines written right under an `insert` line of a workbook's sheet file, by the new row's number or the new column's
// letter, fill the lines it adds; the lines the folder already held keep naming the cells they showed, which the
// insert moves. A new line for an added row written anywhere else could name either row, so it is not written.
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
const jobs = (file: string): string => join(`${file}.ao`, "sheets/Jobs.md");
const DAY = { numFmt: "yyyy-mm-dd" };

/**
 * Sheet "Jobs": a garden's jobs as cell lines, each begun the day after the one before ends. Its refs are text, its
 * dates typed or worked out, and row 5's begin and finish are formulas that read row 4.
 */
function gardenJobs(): XSheet {
  const s = new XSheet("Jobs");
  s.line(1, 1, [{ v: "Ref" }, { v: "Job" }, { v: "Begin" }, { v: "Finish" }, null, { v: "Memo" }]);
  s.line(2, 1, [
    { v: "7" },
    { v: "Garden" },
    { f: "MIN(C3:C6)", v: 48589, s: DAY },
    { f: "MAX(D3:D6)", v: 48598, s: DAY },
  ]);
  s.line(3, 1, [{ v: "7.1" }, { v: "Clear beds" }, { v: 48589, s: DAY }, { v: 48590, s: DAY }]);
  s.line(4, 1, [
    { v: "7.2" },
    { v: "Sow peas" },
    { f: "D3+1", v: 48591 },
    { v: 48593, s: DAY },
    null,
    { v: "Rain first" },
  ]);
  s.line(5, 1, [{ v: "7.3" }, { v: "Stake beans" }, { f: "D4+1", v: 48594 }, { f: "C5+2", v: 48596 }]);
  s.line(6, 1, [
    { v: "7.4" },
    { v: "Harvest" },
    { v: 48598, s: DAY },
    { f: "C6", v: 48598 },
    null,
    { v: "By hand" },
  ]);
  return s;
}

/** Every cell of the saved file's first sheet that holds something: a formula as written, else what it shows. */
function cellsOf(file: string): Record<string, string> {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  const out: Record<string, string> = {};
  for (const row of s?.cells.rowNumbers() ?? [])
    for (const c of s?.cells.row(row) ?? []) {
      const text = c.formula === null ? cellText(c, m.model) : `=${c.formula.stored}`;
      if (text !== "") out[`${String.fromCharCode(64 + c.at.col)}${row}`] = text;
    }
  return out;
}

/** The sheet file with `lines` written right after the line `after`, and `more` after the line `also`. */
async function opened(
  after: string,
  lines: readonly string[],
  [also, more]: readonly [string, string] = ["", ""],
): Promise<string> {
  const file = bookFile("Garden.xlsx", [gardenJobs()]);
  await runAo(["open", file], NO_RENDERER);
  let text = readFileSync(jobs(file), "utf8");
  for (const [line, added] of [[after, lines.join("\n")], [also, more]].filter(([l]) => l !== "")) {
    expect(text).toContain(`\n${line}\n`);
    text = text.replace(`\n${line}\n`, `\n${line}\n${added}\n`);
  }
  writeFileSync(jobs(file), text);
  return file;
}

const NEW_ROW = [
  "insert 1 row after 4",
  "A5: '7.2a",
  "B5: Thin seedlings",
  "C5: 2033-01-15",
  "D5: 2033-01-15",
  "F5: Added",
];

describe("a row inserted and filled by its new number in one save", () => {
  it("holds the new job between the jobs it went between, each old job whole with its formulas", async () => {
    const file = await opened("F4: Rain first", NEW_ROW);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect({ exit: saved.exit, cells: cellsOf(file) }).toEqual({
      exit: 0,
      cells: {
        A1: "Ref",
        B1: "Job",
        C1: "Begin",
        D1: "Finish",
        F1: "Memo",
        A2: "'7",
        B2: "Garden",
        C2: "=MIN(C3:C7)",
        D2: "=MAX(D3:D7)",
        A3: "'7.1",
        B3: "Clear beds",
        C3: "2033-01-10",
        D3: "2033-01-11",
        A4: "'7.2",
        B4: "Sow peas",
        C4: "=D3+1",
        D4: "2033-01-14",
        F4: "Rain first",
        A5: "7.2a",
        B5: "Thin seedlings",
        C5: "2033-01-15",
        D5: "2033-01-15",
        F5: "Added",
        A6: "'7.3",
        B6: "Stake beans",
        C6: "=D4+1",
        D6: "=C6+2",
        A7: "'7.4",
        B7: "Harvest",
        C7: "2033-01-19",
        D7: "=C7",
        F7: "By hand",
      },
    });
  });

  it("names the new row's cells as new in the receipt, and the folder shows both jobs", async () => {
    const file = await opened("F4: Rain first", NEW_ROW);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.text).toContain("A5 (new row) → '7.2a");
    expect(saved.text).toMatch(/row 5 inserted after row 4 \("7\.2"\): rows 5 to 6 are now 6 to 7/u);
    expect(saved.text).not.toContain("Not written");
    const folder = readFileSync(jobs(file), "utf8");
    expect(folder).toMatch(/^B5: Thin seedlings$/mu);
    expect(folder).toMatch(/^B6: Stake beans$/mu);
  });
});

describe("a column inserted and filled by its new letter in one save", () => {
  it("holds the new column's cells, and the old ones moved right whole", async () => {
    const file = await opened("F6: By hand", [
      "insert 1 column after C",
      "D1: Crew",
      "D3: Ana",
      "D4: Ben",
      "D6: Ana",
    ]);
    const saved = await runAo(["save", file], NO_RENDERER);
    const cells = cellsOf(file);
    expect({
      exit: saved.exit,
      d: [cells["D1"], cells["D3"], cells["D4"], cells["D6"]],
      e: [cells["E1"], cells["E2"], cells["E4"], cells["E6"]],
      g: [cells["G1"], cells["G4"], cells["G6"]],
      receipt: saved.text.includes("D1 (new column) → Crew"),
    }).toEqual({
      exit: 0,
      d: ["Crew", "Ana", "Ben", "Ana"],
      e: ["Finish", "=MAX(E3:E6)", "2033-01-14", "=C6"],
      g: ["Memo", "Rain first", "By hand"],
      receipt: true,
    });
  });
});

describe("a new line for an inserted row written away from its insert line", () => {
  it("is not written, names both rows it could mean, and leaves the old job whole", async () => {
    const file = await opened("F6: By hand", ["insert 1 row after 4"], ["F4: Rain first", "F5: Added"]);
    const saved = await runAo(["save", file], NO_RENDERER);
    const cells = cellsOf(file);
    expect({
      row5: [cells["A5"], cells["F5"]],
      row6: [cells["A6"], cells["B6"], cells["C6"], cells["D6"], cells["F6"]],
    }).toEqual({
      row5: [undefined, undefined],
      row6: ["'7.3", "Stake beans", "=D4+1", "=C6+2", undefined],
    });
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain(
      "F5: Added: row 5 is both the row `insert 1 row after 4` adds and the row laid out as 5, which it moves to 6",
    );
    expect(saved.text).toContain(
      "write `F5: Added` for the new row, or `F6: Added` for the row that was 5",
    );
  });
});
