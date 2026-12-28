// One save that inserts a row at the same place in two sheets gives each sheet's new row what a row inserted there on
// its own takes: the look of the row above it and its formula column's fill. Each result is read from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** A sheet of dyes a row, each with its lots and in C twice that, its row 3 given `font`. */
function dyes(name: string, font: { readonly bold?: boolean; readonly italic?: boolean }): XSheet {
  const s = new XSheet(name);
  s.line(1, 1, ["Dye", "Kegs", "Times2"].map((v) => ({ v })));
  const rows: [string, number][] = [
    ["Indigo", 3],
    ["Madder", 2],
    ["Woad", 1],
    ["Kermes", 4],
    ["Alum", 2],
  ];
  rows.forEach(([dye, n], k) => {
    const r = k + 2;
    const look = r === 3 ? { s: { font } } : {};
    s.line(r, 1, [
      { v: dye, ...look },
      { v: n, ...look },
      { f: `B${r}*2`, v: n * 2, ...look },
    ]);
  });
  return s;
}

/** Each sheet's row 4 as saved: its cells' values, a formula as stored with its value, and each cell's font. */
function rowFour(file: string): Record<string, string[]> {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const { model } = m;
  return Object.fromEntries(
    model.sheets.map((s) => [
      s.name,
      [1, 2, 3].map((col) => {
        const c = s.cells.get(4, col);
        const v = c?.cached;
        const shown = v?.kind === "number" ? String(v.n) : v?.kind === "text" ? v.s : "";
        const font = c === undefined ? undefined : model.styles.classOf(c.xf)?.font;
        const look = `${font?.bold === true ? " bold" : ""}${font?.italic === true ? " italic" : ""}`;
        return `${c?.formula == null ? shown : `=${c.formula.stored} → ${shown}`}${look}`;
      }),
    ]),
  );
}

describe("a row inserted at the same place in two sheets in one save", () => {
  it("takes, in each sheet, the look of the row above and its formula column's fill", async () => {
    const file = bookFile("Dyes.xlsx", [dyes("Vats", { italic: true }), dyes("Dyes", { bold: true })]);
    await runAo(["open", file], NO_RENDERER);
    for (const name of ["Vats", "Dyes"]) {
      const path = join(`${file}.ao`, "sheets", `${name}.md`);
      const text = readFileSync(path, "utf8");
      const madder = "3 | Madder | 2 | → 4";
      expect(text).toContain(`\n${madder}\n`);
      const run = [madder, "insert 1 row after 3", "A4: Saffron", "B4: 2"].join("\n");
      writeFileSync(path, text.replace(`\n${madder}\n`, `\n${run}\n`));
    }
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(rowFour(file)).toEqual({
      Vats: ["Saffron italic", "2 italic", "=B4*2 → 4 italic"],
      Dyes: ["Saffron bold", "2 bold", "=B4*2 → 4 bold"],
    });
  });
});
