// A column a save adds to a table, one that stood empty in it or a new one right beside it, takes the look of the
// table's cells in each row: font, size, fill and borders, a formula the number format of what it reads. A share and a
// count beside sums keep a plain number, a format line of the save has the last word, and a word beside one row stays
// as typed.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet, type XCell, type XStyle } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const HEAD: XStyle = { font: { bold: true, name: "Georgia", size: 10 }, fill: "DDEBDD" };
const TOTAL: XStyle = { font: { bold: true, name: "Georgia", size: 10 } };
const body = (numFmt?: string, color?: string): XStyle => ({
  font: { name: "Georgia", size: 10, ...(color === undefined ? {} : { color }) },
  border: "thin",
  ...(numFmt === undefined ? {} : { numFmt }),
});
const APPLES: readonly (readonly [string, number, number, number])[] = [
  ["Codlin", 12.5, 14, 0.05],
  ["Biffin", 8.25, 30, 0.05],
  ["Costard", 11, 7, 0.2],
  ["Russet", 4.5, 52, 0.05],
];

/** Sheet "Apples": rows 2 to 5 of an apple, its price, the baskets sold and the levy in blue, then a bold total row. */
function apples(headings: readonly string[] = ["Apple", "Price", "Baskets", "Levy"]): XSheet {
  const s = new XSheet("Apples");
  s.line(1, 1, headings.map((v) => ({ v, s: HEAD })));
  APPLES.forEach(([apple, price, baskets, levy], k) =>
    s.line(k + 2, 1, [
      { v: apple, s: body() },
      { v: price, s: body("$#,##0.00", "0000FF") },
      { v: baskets, s: body("0", "0000FF") },
      { v: levy, s: body("0%", "0000FF") },
    ]),
  );
  s.line(6, 1, [{ v: "Total", s: TOTAL }, null, { f: "SUM(C2:C5)", v: 103, s: TOTAL }]);
  return s;
}

/** The sheet saved with `lines` under its own and `looks` under its looks: the receipt, and its looks after, a line each. */
async function saved(sheet: XSheet, lines: readonly string[], looks: readonly string[] = [], edit = (t: string) => t) {
  const file = bookFile("Apples.xlsx", [sheet]);
  await runAo(["open", file], NO_RENDERER);
  const [path, format] = [join(`${file}.ao`, "sheets", "Apples.md"), join(`${file}.ao`, "format.md")];
  writeFileSync(path, `${edit(readFileSync(path, "utf8")).trimEnd()}\n${lines.join("\n")}\n`);
  if (looks.length > 0) writeFileSync(format, `${readFileSync(format, "utf8").trimEnd()}\n${looks.join("\n")}\n`);
  const done = await runAo(["save", file], NO_RENDERER);
  expect(done.text).toContain("Saved Apples.xlsx");
  return { receipt: done.text, looks: readFileSync(format, "utf8").split("\n").filter((l) => /^[A-Z]+\d/u.test(l)) };
}

describe("a column added right beside a table", () => {
  it("takes the look of its rows, heading, values and total, its formulas in the format of what they read", async () => {
    const { receipt, looks } = await saved(apples(), [
      "E1: Takings",
      "E2:E5: =B2*C2",
      "E6: =SUM(E2:E5)",
      "F1: Levy due",
      "F2:F5: =E2*D2",
    ]);
    expect(looks).toContain("A1:F1: bold · fill DDEBDD · size 10 · font Georgia");
    expect(looks).toContain("E2:F5: number $#,##0.00 · border · size 10 · font Georgia");
    expect(looks).toContain("E6: number $#,##0.00 · bold · size 10 · font Georgia");
    expect(receipt).toContain("E2:E5 filled with =B2*C2");
    expect(receipt).toContain('F2 shows "$8.75"');
    expect(receipt).toContain("Apples!E1:F5 took the look of D1:D5 beside them");
  });

  it("shows a share as a plain number, not as the money it is a share of", async () => {
    const { looks } = await saved(apples(), ["E1: Share", "E2:E5: =B2/B$2"]);
    expect(looks).toContain("E2:E5: border · size 10 · font Georgia");
  });

  it("has the look a format line of the same save gives it", async () => {
    const { looks } = await saved(apples(), ["E1: Takings", "E2:E5: =B2*C2"], ["E2:E5: number 0.0 · fill FFF2CC"]);
    expect(looks).toContain("E2:E5: number 0.0 · fill FFF2CC · border · size 10 · font Georgia");
  });

  it("is named by the rows it is on after a row the same save puts in", async () => {
    const { receipt } = await saved(apples(), ["E1: Takings", "E2:E5: =B2*C2"], [], (t) =>
      t.replace("\n3 | Biffin", "\n+ | Pippin | $9.00 | 4 | 5%\n3 | Biffin"),
    );
    expect(receipt).toContain("Apples!E1:E6 took the look of D1:D6 beside them");
  });

  it("is none where one row has a word beside it: the word stays as typed", async () => {
    const { receipt, looks } = await saved(apples(), ["E3: ask the grower"]);
    expect(looks.filter((l) => l.startsWith("E"))).toEqual([]);
    expect(receipt).not.toContain("took the look");
  });
});

/** Sheet "Apples" of two years' takings with an empty column headed 2033 between them and their sum. */
function years(): XSheet {
  const s = new XSheet("Apples");
  s.line(1, 1, ["Apple", "In 2031", "In 2032", "In 2033", "Sum"].map((v) => ({ v, s: HEAD })));
  APPLES.forEach(([apple, a, b], k) => {
    const sum: XCell = { f: `SUM(B${k + 2}:D${k + 2})`, v: 100 * (a + b), s: body("#,##0") };
    s.line(k + 2, 1, [{ v: apple, s: body() }, { v: 100 * a, s: body("#,##0") }, { v: 100 * b, s: body("#,##0") }, null, sum]);
  });
  return s;
}

it("numbers typed in a table's empty column take the format its row's other numbers all have", async () => {
  const { receipt, looks } = await saved(years(), ["D2: 1250", "D3: 4100", "D4: 980", "D5: 2300"]);
  expect(looks).toContain("B2:E5: number #,##0 · border · size 10 · font Georgia");
  expect(receipt).toContain("Apples!D2:D5 took the look of C2:C5 beside them");
});

it("a number its row's format would cut keeps its digits", async () => {
  const { looks } = await saved(years(), ["D2: 1250.75", "D3: 4100.25", "D4: 980.5", "D5: 2300.5"]);
  expect(looks).toContain("D2:D5: border · size 10 · font Georgia");
});
