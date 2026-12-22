// A line typed in the wrong file of a workbook's folder is read in the file its kind goes in, and the receipt says
// where: `A1:C4: table Punts` in a sheet's file wrote the words "table Punts" over every cell of the table and said
// nothing, and `frozen at A2` there was refused though its words say what is meant. Words that may be a cell's own text
// are written, and named.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Punts": three punts, their thwarts and their fare. */
function punts(): string {
  const s = new XSheet("Punts");
  s.line(1, 1, [{ v: "Punt" }, { v: "Thwarts" }, { v: "Strakes" }]);
  [["Coracle", 2, 12], ["Randan", 4, 20.5], ["Sculler", 1, 9]].forEach((r, k) => s.line(k + 2, 1, r.map((v) => ({ v }))));
  return bookFile("Punts.xlsx", [s]);
}

/** The save of a file of the folder with `line` added at its end; a heading for the sheet first in format.md. */
async function typed(at: string, line: string): Promise<{ readonly file: string; readonly text: string; readonly exit: number }> {
  const file = punts();
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, at);
  const text = readFileSync(path, "utf8").trimEnd();
  const head = at === "format.md" && !text.includes("## Punts") ? "\n\n## Punts" : "";
  writeFileSync(path, `${text}${head}\n${line}\n`);
  const saved = await runAo(["save", file], NO_RENDERER);
  return { file, text: saved.text, exit: saved.exit };
}
const now = (file: string, at: string): string => readFileSync(join(`${file}.ao`, at), "utf8");

describe("a line typed in a sheet's file that goes elsewhere", () => {
  for (const [line, at, held] of [
    ["A1:C4: table Punts", "format.md", /^A1:C4: table Punts/mu],
    ["table Punts: A1:C4", "format.md", /^A1:C4: table Punts/mu],
    ["A1:C1: bold · fill DDEBF7", "format.md", /^A1:C1: bold · fill DDEBF7$/mu],
    ["A1:C1: bold", "format.md", /^A1:C1: bold$/mu],
    ["C2:C4: number #,##0.00", "format.md", /^C2:C4: number #,##0\.00$/mu],
    ["A1: fill DDEBF7", "format.md", /^A1: fill DDEBF7$/mu],
    ["column A: width 20", "format.md", /^widths: .*A 20/mu],
    ["A: width 20", "format.md", /^widths: .*A 20/mu],
    ["widths: A 20 · B 9", "format.md", /^widths: A 20 · B 9/mu],
    ["C2:C4: red when value > 10", "format.md", /^conditional C2:C4: .*10/mu],
    ["B2:B4: takes one of: 1, 2, 4", "format.md", /^validation B2:B4: takes one of: 1, 2, 4/mu],
    ["frozen at A2", "book.md", /^1\. Punts · .*frozen at A2/mu],
    ["freeze row 1", "book.md", /^1\. Punts · .*frozen at A2/mu],
    ["A4 · landscape", "book.md", /^1\. Punts · .*A4.*landscape/mu],
    ['chart: column "Strakes" · at E2:K15 · categories A2:A4 · series C2:C4 named C1', "charts.md", /^chart 1: column "Strakes"/mu],
  ] as const)
    it(`reads \`${line}\` in ${at}`, async () => {
      const { file, text, exit } = await typed("sheets/Punts.md", line);
      expect(exit, text).toBe(0);
      expect(text).toContain(`: sheets/Punts.md line 7 (${line})`);
      expect(text).toContain(`Read in ${at} `);
      expect(now(file, at)).toMatch(held);
      expect(now(file, "sheets/Punts.md")).toMatch(/^1 \| Punt \| Thwarts \| Strakes\n2 \| Coracle \| 2 \| 12/mu);
    });

  it("writes a lone word of a look as a cell's text, and says what it wrote", async () => {
    const { file, text } = await typed("sheets/Punts.md", "A2: bold");
    expect(now(file, "sheets/Punts.md")).toMatch(/^2 \| bold \| 2/mu);
    expect(text).toContain('A2 now says "bold": where its look was meant, write `A2: bold` under ## Punts in format.md');
  });

  it("refuses a look no save makes, where it wrote its words over the cells", async () => {
    const { file, text, exit } = await typed("sheets/Punts.md", "A1:C4: rotate 90");
    expect(exit).toBe(1);
    expect(text).toContain('"rotate 90" is no word of a look');
    expect(now(file, "sheets/Punts.md")).toMatch(/^1 \| Punt \| Thwarts \| Strakes$/mu);
  });

  it("says that cells between bars after one cell's address are that cell's text", async () => {
    const { text } = await typed("sheets/Punts.md", "A6: Dory | 3 | 15");
    expect(text).toContain("cells side by side are a row's line, `6 | Dory | 3 | 15`");
  });
});

describe("a line typed in format.md that goes elsewhere", () => {
  it("reads a formula in the sheet's file", async () => {
    const { file, exit, text } = await typed("format.md", "C5: =SUM(C2:C4)");
    expect(exit, text).toBe(0);
    expect(now(file, "sheets/Punts.md")).toContain("=SUM(C2:C4) → 41.5");
  });

  it("reads a width said another way, and a freeze on the sheet's line of book.md", async () => {
    expect(now((await typed("format.md", "A:A: width 20")).file, "format.md")).toMatch(/^widths: .*A 20/mu);
    expect(now((await typed("format.md", "frozen at A2")).file, "book.md")).toMatch(/^1\. Punts · .*frozen at A2/mu);
  });
});
