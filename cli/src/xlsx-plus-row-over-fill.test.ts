// A `+ |` line that types a value or a formula in a column whose rows hold one formula: the row is inserted, takes the
// column's formula as any new row does, and the typed cell is written over it, as a cell line under an insert line
// is. The whole row was refused for that one cell.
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

/** Sheet "Bolter": a strain a row, its bushels, in C twice them; the bushels summed in row 6. */
function bolter(): XSheet {
  const s = new XSheet("Bolter");
  s.line(1, 1, [{ v: "Strain" }, { v: "Bushels" }, { v: "Groats" }]);
  const rows: [string, number][] = [
    ["Emmer", 3],
    ["Einkorn", 1],
    ["Durum", 4],
    ["Kamut", 2],
  ];
  rows.forEach(([strain, n], k) =>
    s.line(k + 2, 1, [{ v: strain }, { v: n }, { f: `B${k + 2}*2`, v: n * 2 }]),
  );
  s.line(6, 1, [{ v: "All" }, { f: "SUM(B2:B5)", v: 10 }, { f: "SUM(C2:C5)", v: 20 }]);
  return s;
}

/** Rows 3 to 5 of the saved sheet: each cell's value, a formula as stored with its value. */
function rows(file: string): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return [3, 4, 5].map((row) =>
    [...(s?.cells.row(row) ?? [])]
      .map((c) => {
        const v = c.cached;
        const shown = v?.kind === "number" ? String(v.n) : v?.kind === "text" ? v.s : "";
        return c.formula === null ? shown : `=${c.formula.stored} → ${shown}`;
      })
      .join(" | "),
  );
}

/** The book opened, `line` put right under Einkorn's row line, and saved. */
async function saved(line: string): Promise<{ file: string; text: string }> {
  const file = bookFile("Bolter.xlsx", [bolter()]);
  await runAo(["open", file], COMMAND_ENV);
  const path = join(`${file}.ao`, "sheets", "Bolter.md");
  const text = readFileSync(path, "utf8");
  const einkorn = "3 | Einkorn | 1 | → 2";
  expect(text).toContain(`\n${einkorn}\n`);
  writeFileSync(path, text.replace(`\n${einkorn}\n`, `\n${einkorn}\n${line}\n`));
  return { file, text: (await savedByCommand(file)).text };
}

describe("a `+ |` line with a cell of its own in a formula column", () => {
  it("a typed value: the row is inserted and the value written over the column's formula", async () => {
    const s = await saved("+ | Spelt | 2 | 7");
    expect(s.text).not.toContain("Not written");
    expect(rows(s.file)).toEqual(["Einkorn | 1 | =B3*2 → 2", "Spelt | 2 | 7", "Durum | 4 | =B5*2 → 8"]);
  });

  it("a formula: the row is inserted and the formula written, reading its own row", async () => {
    const s = await saved("+ | Spelt | 2 | =B4*5");
    expect(s.text).not.toContain("Not written");
    expect(rows(s.file)[1]).toBe("Spelt | 2 | =B4*5 → 10");
  });

  it("a formula reads its own row where the save leaves it, under a row inserted above", async () => {
    const file = bookFile("Bolter.xlsx", [bolter()]);
    await runAo(["open", file], COMMAND_ENV);
    const path = join(`${file}.ao`, "sheets", "Bolter.md");
    const text = readFileSync(path, "utf8")
      .replace("\n2 | Emmer | 3 | → 6\n", "\n2 | Emmer | 3 | → 6\n+ | Bere | 1\n")
      .replace("\n3 | Einkorn | 1 | → 2\n", "\n3 | Einkorn | 1 | → 2\n+ | Spelt | 2 | =B4*5\n");
    writeFileSync(path, text);
    const s = await savedByCommand(file);
    expect(s.text).not.toContain("Not written");
    expect(s.text).toContain("C4: =B4*5, reads row 4 in B4 as the new row (saved as =B5*5 in C5)");
    expect(rows(file)).toEqual([
      "Bere | 1 | =B3*2 → 2",
      "Einkorn | 1 | =B4*2 → 2",
      "Spelt | 2 | =B5*5 → 10",
    ]);
  });
});
