// A cell line holds one cell. A second cell's line written after a bar on it, `A6: Cones counted | B6: =COUNTA(…)`,
// is not written as the first cell's text: the receipt names it not written with the two lines to write. Text that
// holds a bar and an address the folder shows kept as text with ', so a save reads it back as the text it is.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { COMMAND_ENV, savedByCommand } from "./testing/command.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "./xlsx/layout.ts";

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
  it("is not written as the first cell's text, and the receipt names the two lines to write", async () => {
    const [file] = await opened(appended("A6: Cones counted | B6: =COUNTA(A2:A4) → 3", "A7: Wads"));
    const saved = await savedByCommand(file);
    expect(saved.text).toContain("A6: Cones counted | B6: =COUNTA(A2:A4) → 3");
    expect(saved.text).toContain('write each on a line of its own: "A6: Cones counted" and "B6: =COUNTA(A2:A4)"');
    const cells = cellsOf(file);
    expect([cells.A6, cells.B6, cells.A7]).toEqual([undefined, undefined, "Wads"]);
  });

  it("names each of three cells' lines", async () => {
    const [file] = await opened(appended("A6: Cones | B6: 3 | C6: =B6*2"));
    const saved = await savedByCommand(file);
    expect(saved.text).toContain('write each on a line of its own: "A6: Cones", "B6: 3" and "C6: =B6*2"');
    expect(cellsOf(file).A6).toBeUndefined();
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
