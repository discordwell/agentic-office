// A look line giving a range another cell's whole look and a word more, `like Saggar!A1 · wrap`, sets that look and then
// the word over it, as two lines for the range would: it was refused, in words a format call reads, with no line to
// write instead, so a copied border and a wrap could not be asked for together.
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

/** Sheet "Saggar": a header in bold on a fill, bordered, over one row. */
function saggar(): XSheet {
  const s = new XSheet("Saggar");
  const head = { font: { bold: true }, fill: "D9E1F2", border: "thin" } as const;
  s.line(1, 1, [{ v: "Kiln", s: head }, { v: "Firings", s: head }]);
  s.line(2, 1, [{ v: "Round" }, { v: 14 }]);
  return s;
}

/** Sheet "Glost": long headers in bold, over one row. */
function glost(): XSheet {
  const s = new XSheet("Glost");
  const bold = { font: { bold: true } };
  const heads = ["Pugmill batch", "Grog in the clay body", "Pots out whole per firing"];
  s.line(1, 1, heads.map((v) => ({ v, s: bold })));
  s.line(2, 1, [{ v: "North" }, { v: 3 }, { v: 7 }]);
  return s;
}

/** The look of Glost's cell `col` in row 1 as saved: bold, fill, border, wrap. */
function headOf(file: string, col: number): string {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets.find((x) => x.name === "Glost");
  const c = s?.cells.get(1, col);
  const k = c === undefined ? undefined : m.model.styles.classOf(c.xf);
  const words = [k?.font.bold === true ? "bold" : "", String(k?.fill), k?.border ? "border" : ""];
  return [...words, k?.align.wrap === true ? "wrap" : ""].filter((w) => w !== "").join(" ");
}

describe("a look line with like and a word more", () => {
  it("gives the range the cell's whole look and the word over it", async () => {
    const file = bookFile("Glost.xlsx", [saggar(), glost()]);
    await runAo(["open", file], COMMAND_ENV);
    const format = join(`${file}.ao`, "format.md");
    const text = readFileSync(format, "utf8");
    const glostLine = /^(## Glost\n)A1:C1: bold$/mu;
    expect(text).toMatch(glostLine);
    writeFileSync(format, text.replace(glostLine, "$1A1:C1: like Saggar!A1 · wrap"));
    const saved = await savedByCommand(file);
    for (const col of [1, 2, 3]) expect(headOf(file, col)).toBe("bold D9E1F2 border wrap");
    expect(saved.text).not.toContain("Not written");
    expect(saved.text).toMatch(/^Saved Glost\.xlsx: 1 change written\./mu);
    expect(saved.text).toMatch(/^- format\.md line \d+: like Saggar!A1 · wrap \(sheet Glost\)$/mu);
  });
});
