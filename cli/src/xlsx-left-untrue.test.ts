// What a workbook save leaves untrue in words: a sentence in a cell, a note, a chart's title or a page's footer that
// quotes a figure or a day a cell showed before the save and does not now, whether the save wrote the cell or a formula
// worked it out anew. Named once with the words there and what to write; two cells with one figure are two things.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { withPart } from "./testing/book-part.ts";

afterEach(removeCopies);

const MONEY = { numFmt: "$#,##0" };

/** Sheet "Clay": four loads with their cost and a formula's total; sheet "Words": what is said of them. */
function yard(words: readonly string[], footer = ""): string {
  const clay = new XSheet("Clay");
  clay.line(1, 1, [{ v: "Load" }, { v: "Cost" }]);
  [
    ["Red", 14320],
    ["Grey", 6150],
    ["White", 6150],
    ["Slip", 980],
  ].forEach(([name = "", cost = 0], k) => clay.line(k + 2, 1, [{ v: name }, { v: cost, s: MONEY }]));
  clay.line(7, 1, [{ v: "All clay" }, { f: "SUM(B2:B5)", v: 27600, s: MONEY }]);
  clay.notes.push({ ref: "B7", author: "Ysolt Fenn", text: "Agrees with the book: $27,600 paid by June." });
  const said = new XSheet("Words");
  words.forEach((w, k) => said.put(k + 1, 1, { v: w }));
  const bytes = writeXlsx({ title: "Yard", sheets: [clay, said], names: [], date1904: false });
  const part = "xl/worksheets/sheet2.xml";
  return written(
    "Yard.xlsx",
    footer === ""
      ? bytes
      : withPart(bytes, part, "</sheetData>", `</sheetData><headerFooter><oddFooter>&amp;L${footer}&amp;RPage &amp;P</oddFooter></headerFooter>`),
  );
}

async function left(file: string, part: string, from: string, to: string): Promise<string[]> {
  await runAo(["open", file], {});
  const path = join(`${file}.ao`, part);
  const text = readFileSync(path, "utf8");
  expect(text).toContain(from);
  writeFileSync(path, text.replace(from, to));
  const saved = await runAo(["save", file], {});
  expect(saved.text).toContain("Saved Yard.xlsx");
  return saved.text.split("\n").filter((l) => l.includes(" still stands in "));
}

describe("words that quote a workbook's figure", () => {
  it("are named where the cell they quote shows another: a sentence, a footer and a note", async () => {
    const file = yard(["The yard spent $27,600 on clay.", "Red clay took $14,320 of it."], "Clay $27,600 in all");
    expect(await left(file, "sheets/Clay.md", "$14,320", "$13,620")).toEqual([
      '"$14,320", changed to "$13,620" in Clay!B2, still stands in Words!A2 ("Red clay took $14,320 of it."). Write "$13,620" there, unless it means another figure.',
      '"$27,600", changed to "$26,900" in Clay!B7, still stands in the note on Clay!B7 ("Agrees with the book: $27,600 paid by June."), the page header or footer of Words (book.md) ("Clay $27,600 in all Page &P") and Words!A1 ("The yard spent $27,600 on clay."). Write "$26,900" there, unless it means another figure.',
    ]);
  });

  it("are not named for another cell with the same figure, nor for one a row put in above only moved", async () => {
    const file = yard(["The yard spent $27,600 on clay."]);
    expect(await left(file, "sheets/Words.md", "A1: The yard", "insert 1 row after 0\nA1: Clay\nA2: The yard")).toEqual([]);
    const same = yard(["White clay took $6,150."]);
    expect((await left(same, "sheets/Clay.md", "$6,150", "$6,160")).filter((l) => l.startsWith('"$6,150"'))).toEqual([]);
  });
});
