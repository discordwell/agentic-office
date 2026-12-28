// A look line grown over a new row and given a word more, whose border format.md shows and a save sets only with a
// cell's whole look, gives the new row that border from a cell of the line that has it: no cell has the line's whole
// look yet, as its number format is new. The line was listed as written and as not written, and the new row took the
// number format and the fill but no border.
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

/** Sheet "Rakes": tines and their hours, the hours filled and bordered, and a fourth tine with no hours yet. */
function rakes(): XSheet {
  const s = new XSheet("Rakes");
  const bold = { font: { bold: true } };
  s.line(1, 1, [{ v: "Tine", s: bold }, { v: "Hours", s: bold }]);
  const hours = { fill: "FFF2CC", border: "thin" } as const;
  const tines: [string, number][] = [["Swathe", 3], ["Wicket", 1.5], ["Firings", 4]];
  for (const [k, [tine, h]] of tines.entries()) s.line(k + 2, 1, [{ v: tine }, { v: h, s: hours }]);
  s.put(5, 1, { v: "Furze" });
  return s;
}

/** Cell B`row` of the saved sheet: its number format and whether it is filled and bordered. */
function lookOf(file: string, row: number): string {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const c = m.model.sheets[0]?.cells.get(row, 2);
  const k = c === undefined ? undefined : m.model.styles.classOf(c.xf);
  const border = k?.border === true ? "border" : "none";
  return `${String(k?.numberFormat.code)} ${String(k?.fill)} ${border}`;
}

describe("a bordered look line grown over a new row with a new number format", () => {
  it("gives the new row the border of a cell of the line, and the receipt one answer", async () => {
    const file = bookFile("Rakes.xlsx", [rakes()]);
    await runAo(["open", file], COMMAND_ENV);
    const format = join(`${file}.ao`, "format.md");
    const text = readFileSync(format, "utf8");
    expect(text).toMatch(/^B2:B4: fill FFF2CC · border$/mu);
    writeFileSync(
      format,
      text.replace(/^B2:B4: .*$/mu, "B2:B5: number 0.00 · fill FFF2CC · border"),
    );
    const sheet = join(`${file}.ao`, "sheets", "Rakes.md");
    writeFileSync(sheet, `${readFileSync(sheet, "utf8").replace(/\n*$/u, "\n")}B5: 2.5\n`);
    const saved = await savedByCommand(file);
    for (const row of [2, 3, 4, 5]) expect(lookOf(file, row)).toBe("0.00 FFF2CC border");
    expect(saved.text).not.toContain("Not written");
    expect(saved.text).toMatch(/^Saved Rakes\.xlsx: 2 changes written\./mu);
    expect(saved.text).toMatch(
      /^- format\.md line \d+: number 0\.00 · fill FFF2CC · border, border on B5 copied from B2$/mu,
    );
  });
});
