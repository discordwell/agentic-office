// A second cell's line written after a bar on a cell's line, `A6: Cones counted | B6: =COUNTA(…)`, is that cell's, not
// text of the first. Text that holds a bar and an address the folder shows kept as text with ', so a save reads it back as the text it is.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { COMMAND_ENV, savedByCommand } from "./testing/command.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

/** Sheet "Saggar": a cone and its wads a row, rows 2 to 4, and in A8 text that holds a bar and an address. */
function saggar(): XSheet {
  const s = new XSheet("Saggar");
  s.line(1, 1, [{ v: "Cone" }, { v: "Wads" }]);
  s.line(2, 1, [{ v: "Bisque" }, { v: 4 }]);
  s.line(3, 1, [{ v: "Grog" }, { v: 7 }]);
  s.line(4, 1, [{ v: "Fettle" }, { v: 2 }]);
  s.put(8, 1, { v: "Pug | Q1: two firings" });
  return s;
}

/** Sheet "Saggar" as a table: a cone, its wads and its firings a row, rows 2 to 5. */
function wide(): XSheet {
  const s = new XSheet("Saggar");
  s.line(1, 1, [{ v: "Cone" }, { v: "Wads" }, { v: "Firings" }]);
  (
    [
      ["Bisque", 4, 12],
      ["Grog", 7, 21],
      ["Fettle", 2, 6],
      ["Spinel", 5, 15],
    ] as const
  ).forEach((row, k) => s.line(k + 2, 1, row.map((v) => ({ v }))));
  return s;
}

/** The saved sheet's cells: a formula as stored, else its value as text. */
function cellsOf(file: string): Record<string, string> {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const out: Record<string, string> = {};
  const s = m.model.sheets[0];
  for (const row of s?.cells.rowNumbers() ?? [])
    for (const c of s?.cells.row(row) ?? []) {
      const v = c.cached;
      const shown = v?.kind === "number" ? String(v.n) : v?.kind === "text" ? v.s : "";
      out[`${String.fromCharCode(64 + c.at.col)}${row}`] = c.formula === null ? shown : `=${c.formula.stored}`;
    }
  return out;
}

/** The book opened, its sheet file read, and that file rewritten by `edit`. */
async function opened(edit: (text: string) => string): Promise<[string, string]> {
  const file = bookFile("Saggar.xlsx", [saggar()]);
  await runAo(["open", file], COMMAND_ENV);
  const path = join(`${file}.ao`, "sheets", "Saggar.md");
  const text = readFileSync(path, "utf8");
  writeFileSync(path, edit(text));
  return [file, text];
}

const appended =
  (...lines: string[]) =>
  (text: string): string =>
    `${text.replace(/\n+$/u, "")}\n${lines.join("\n")}\n`;

describe("a second cell's line after a bar on a cell line", () => {
  it("writes each cell at its own address, not both in the first", async () => {
    const [file] = await opened(appended("A6: Cones counted | B6: =COUNTA(A2:A4) → 3", "A7: Wads"));
    const saved = await savedByCommand(file);
    expect(saved.text).not.toContain("Not written");
    const cells = cellsOf(file);
    expect([cells.A6, cells.B6, cells.A7]).toEqual(["Cones counted", "=COUNTA(A2:A4)", "Wads"]);
  });

  it("writes three cells of one line, and those of two rows", async () => {
    const [file] = await opened(appended("A6: Cones | B6: 3 | C6: =B6*2", "A10: Bisque | A11: Grog | C11: 7"));
    const saved = await savedByCommand(file);
    expect(saved.text).not.toContain("Not written");
    const cells = cellsOf(file);
    expect([cells.A6, cells.B6, cells.C6]).toEqual(["Cones", "3", "=B6*2"]);
    expect([cells.A10, cells.B10, cells.A11, cells.B11, cells.C11]).toEqual(["Bisque", undefined, "Grog", undefined, "7"]);
  });

  it("writes rows typed so, a line each", async () => {
    const typed = ["A10: Cone | B10: Muffles | C10: Twice", "A11: Bisque | B11: 6 | C11: =B11*2", "A12: Grog | B12: 5 | C12: =B12*2"];
    const [file] = await opened(appended(...typed));
    const saved = await savedByCommand(file);
    expect(saved.text).not.toContain("Not written");
    const cells = cellsOf(file);
    expect([cells.C10, cells.B11, cells.C11, cells.A12, cells.C12]).toEqual(["Twice", "6", "=B11*2", "Grog", "=B12*2"]);
  });

  it("changes those cells in the row's line in its block, its other cells as they are", async () => {
    const file = bookFile("Saggar.xlsx", [wide()]);
    await runAo(["open", file], COMMAND_ENV);
    const path = join(`${file}.ao`, "sheets", "Saggar.md");
    const text = readFileSync(path, "utf8");
    expect(text).toContain("\n3 | Grog | 7 | 21\n");
    writeFileSync(path, `${text.trimEnd()}\nA3: Grog fine | B3: 8\n`);
    const saved = await savedByCommand(file);
    expect(saved.text).not.toContain("Not written");
    const cells = cellsOf(file);
    expect([cells.A3, cells.B3, cells.C3]).toEqual(["Grog fine", "8", "21"]);
  });
});

describe("text that holds a bar and an address", () => {
  it("shows kept as text, and a save after another edit keeps it", async () => {
    const [file, before] = await opened(appended("A7: Wads"));
    expect(before).toContain("A8: 'Pug | Q1: two firings");
    const saved = await savedByCommand(file);
    expect(saved.text).not.toContain("Not written");
    expect(cellsOf(file).A8).toBe("Pug | Q1: two firings");
  });

  it("is written as typed after a '", async () => {
    const [file] = await opened(appended("A6: 'Cones | B6: 3"));
    const saved = await savedByCommand(file);
    expect(saved.text).not.toContain("Not written");
    expect([cellsOf(file).A6, cellsOf(file).B6]).toEqual(["Cones | B6: 3", undefined]);
  });
});
