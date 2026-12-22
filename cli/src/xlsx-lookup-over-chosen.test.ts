// A lookup over columns put side by side by CHOOSE({1,2},…) or IF({1,0},…), as people write one to look to the left:
// the value stored is the one Excel shows; where the columns are read in another way no value is stored, and the save
// says what to write.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Trees in A2:C5: rows of girth, tree and height; `formula` in G9, saved, and what its line then reads. */
async function saved(formula: string): Promise<{ readonly line: string; readonly text: string }> {
  const s = new XSheet("Girths");
  s.line(1, 1, [{ v: "Girth" }, { v: "Tree" }, { v: "Height" }]);
  s.line(2, 1, [{ v: 12 }, { v: "Beech" }, { v: 30 }]);
  s.line(3, 1, [{ v: 7 }, { v: "Hornbeam" }, { v: 9 }]);
  s.line(4, 1, [{ v: 21 }, { v: "Whitebeam" }, { v: 26 }]);
  s.line(5, 1, [{ v: 4 }, { v: "Hazel" }, { v: 5 }]);
  const file = written("Girths.xlsx", writeXlsx({ title: "Girths", sheets: [s], names: [], date1904: false }));
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "sheets/Girths.md");
  writeFileSync(path, `${readFileSync(path, "utf8")}\nG9: ${formula}\n`);
  const { text } = await runAo(["save", file], NO_RENDERER);
  return { line: readFileSync(path, "utf8").split("\n").find((l) => l.startsWith("G9: ")) ?? "", text };
}

describe("a lookup over columns a list in braces puts side by side", () => {
  for (const [formula, value] of [
    ['=VLOOKUP("Hornbeam",CHOOSE({1,2},B2:B5,A2:A5),2,FALSE)', "7"],
    ['=VLOOKUP("Whitebeam",CHOOSE({2,1},$A:$A,$B:$B),2,0)', "21"],
    ['=VLOOKUP("Hazel",CHOOSE({1,2,3},B2:B5,A2:A5,C2:C5),3,FALSE)', "5"],
    ['=VLOOKUP("Whitebeam",IF({1,0},B2:B5,A2:A5),2,FALSE)', "21"],
    ['=VLOOKUP(VLOOKUP(5,CHOOSE({1,2},C2:C5,B2:B5),2,0),CHOOSE({1,2},B2:B5,A2:A5),2,0)*2', "8"],
    ['=IFERROR(VLOOKUP("Elder",CHOOSE({1,2},B2:B5,A2:A5),2,FALSE),"none")', "none"],
    ['=HLOOKUP(12,CHOOSE({1;2},A2:C2,A3:C3),2,FALSE)', "7"],
  ] as const)
    it(`stores what Excel shows for ${formula}`, async () => {
      expect((await saved(formula)).line).toBe(`G9: ${formula} → ${value}`);
    });

  for (const formula of [
    "=SUM(CHOOSE({1,2},A2:A5,C2:C5))",
    '=MATCH("Whitebeam",CHOOSE({1},B2:B5),0)',
    '=VLOOKUP("Whitebeam",CHOOSE({1,2},B2:B5,A2:A5),COLUMN(B1),FALSE)',
  ])
    it(`stores no value for ${formula}, which it says`, async () => {
      const { line, text } = await saved(formula);
      expect(line).toBe(`G9: ${formula} →`);
      expect(text).toContain("a list in braces giving several ranges side by side: name the cells themselves");
    });
});
