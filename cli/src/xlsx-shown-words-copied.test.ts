// A look line copied from one range to another, its words shown in format.md and set by a save only with a cell's whole
// look (a size, a font), is set as the whole look of a cell that has those words, every one, and the receipt names
// that cell. It was refused, with the `like` line to write in its place, so the copy took a second save.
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

/** Sheet "Tithe": a title in bold 14, then barns and their sheaves, and a second title's words under them, plain. */
function tithe(): XSheet {
  const s = new XSheet("Tithe");
  s.put(1, 1, { v: "Barns", s: { font: { bold: true, size: 14 } } });
  s.line(2, 1, [{ v: "Barn" }, { v: "Sheaves" }]);
  s.line(3, 1, [{ v: "North" }, { v: 40 }]);
  s.line(4, 1, [{ v: "South" }, { v: 25 }]);
  s.put(6, 1, { v: "Second barns" });
  return s;
}

/** The size and boldness of cell `row`, `col` of the saved sheet. */
function fontOf(file: string, row: number, col: number): string {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const c = m.model.sheets[0]?.cells.get(row, col);
  const f = c === undefined ? undefined : m.model.styles.classOf(c.xf)?.font;
  return `${f?.bold === true ? "bold " : ""}${String(f?.size)}`;
}

describe("a look line copied with a size format.md shows", () => {
  it("is set as the whole look of a cell that has its words, which the receipt names", async () => {
    const file = bookFile("Tithe.xlsx", [tithe()]);
    await runAo(["open", file], COMMAND_ENV);
    const format = join(`${file}.ao`, "format.md");
    const text = readFileSync(format, "utf8");
    expect(text).toMatch(/^A1: bold · size 14$/mu);
    writeFileSync(format, `${text.replace(/\n*$/u, "\n")}A6: bold · size 14\n`);
    const saved = await savedByCommand(file);
    expect(saved.text).not.toContain("Not written");
    expect(fontOf(file, 6, 1)).toBe("bold 14");
    expect(saved.text).toMatch(/^- format\.md line \d+: bold · size 14, set as A1's look, each cell's number format kept$/mu);
  });
});
