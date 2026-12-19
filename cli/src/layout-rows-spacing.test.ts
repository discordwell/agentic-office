// A new table that lays out the document's lines a row a line and draws no lines sits as those lines would outside it:
// its cells have no room above or below their words, as Word's Normal Table has none, while a ruled one, or one whose
// rows are each a block of several paragraphs, keeps the room that parts its rows; and a
// list item that ends a cell above a list item in the next row's cell of its column has no space after, as its list's
// items have none between them, so bullets row by row are spaced as the same bullets in one list. Directly and tracked.
import { rmSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const END = "⟦end of the document⟧";
const ROWS = [
  "| # Satchel | # Bagages |",
  "| - Galoshes | - Bottes |",
  "| - A map | - Une carte |",
  "| - A hat | - Un chapeau |",
  "| Off at nine. | Départ à neuf heures. |",
];

async function saved(head: string, track: boolean): Promise<string> {
  const file = written("Hobnet walk.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => ["Hobnet walk.", head, ...ROWS, ...ls.filter((l) => l.includes(END))]);
  const out = await runAo(["save", file, ...(track ? ["--track"] : [])], {});
  expect(out.text).not.toMatch(/Not saved|Not written/u);
  expect(out.exit).toBe(0);
  return file;
}

const table = (file: string): string => /<w:tbl>[\s\S]*?<\/w:tbl>/u.exec(mainXml(file))?.[0] ?? "";
/** Each cell paragraph's words and its own space after in twentieths of a point, null where it sets none. */
const after = (xml: string): [string, string | null][] =>
  [...xml.matchAll(/<w:p>([\s\S]*?)<\/w:p>/gu)].map((m) => [
    [...(m[1] ?? "").matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/gu)].map((t) => t[1]).join(""),
    /<w:spacing [^>]*w:after="(\d+)"/u.exec(m[1] ?? "")?.[1] ?? null,
  ]);

describe("a table of the document's lines", () => {
  for (const track of [false, true]) {
    const how = track ? ", tracked" : "";
    it(`with no lines has no room above or below its cells' words${how}`, async () => {
      const file = await saved("[no lines · widths 200 pt, 200 pt] ⟦table⟧", track);
      const props = /<w:tblPr>[\s\S]*?<\/w:tblPr>/u.exec(table(file))?.[0] ?? "";
      expect(props).not.toMatch(/<w:(?:top|bottom) w:w="[1-9]/u);
    });

    it(`spaces bullets row by row as one list spaces them${how}`, async () => {
      const file = await saved("[no lines · widths 200 pt, 200 pt] ⟦table⟧", track);
      expect(after(table(file))).toEqual([
        ["Satchel", null],
        ["Bagages", null],
        ["Galoshes", "0"],
        ["Bottes", "0"],
        ["A map", "0"],
        ["Une carte", "0"],
        ["A hat", null],
        ["Un chapeau", null],
        ["Off at nine.", null],
        ["Départ à neuf heures.", null],
      ]);
    });
  }

  it("of blocks, several paragraphs in a cell of each row, keeps room between rows", async () => {
    const file = written("Hobnet hampers.docx", new Uint8Array());
    rmSync(file);
    expect((await runAo(["new", file], {})).exit).toBe(0);
    const rows = [
      "| Hamper ¶ [Heading 1] Pimbrel ¶ Twine |",
      "| Hamper ¶ [Heading 1] Tarnwick ¶ Pegs |",
    ];
    editBody(file, (ls) => ["[no lines] ⟦table⟧", ...rows, ...ls.filter((l) => l.includes(END))]);
    expect((await runAo(["save", file], {})).exit).toBe(0);
    const props = /<w:tblPr>[\s\S]*?<\/w:tblPr>/u.exec(table(file))?.[0] ?? "";
    expect(props).toMatch(/<w:tblCellMar><w:top w:w="72" w:type="dxa"\/>/u);
  });

  it("ruled, keeps room above and below its cells' words", async () => {
    const file = await saved("[Table Grid · widths 200 pt, 200 pt] ⟦table⟧", false);
    const props = /<w:tblPr>[\s\S]*?<\/w:tblPr>/u.exec(table(file))?.[0] ?? "";
    expect(props).toMatch(/<w:tblCellMar><w:top w:w="72" w:type="dxa"\/>/u);
  });
});
