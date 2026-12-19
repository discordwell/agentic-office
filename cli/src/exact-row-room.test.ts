// A new table's row of exact height draws as high as asked in Word. Word draws a row whose w:trHeight is exact as
// that height plus the largest bottom padding of the row's cells (MS-OI29500 2.1.180 d), so the height written and
// the padding below the row's cells add up to the height asked: a sheet of two 143.5 mm labels on an A4 page with
// 4.5 mm margins (288 mm of text) fits only so.
import { rmSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const A4 = "[A4 portrait · margins 4.5 mm] ⟦end of the document⟧";
const LETTER = "[Letter portrait · margins 72 pt] ⟦end of the document⟧";

/** A new Word file with an A4 page whose body.md is `lines`, saved, directly or tracked; the save's answer. */
async function made(lines: readonly string[], track: boolean) {
  const file = written("Sheet.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => ls.map((l) => (l.includes("⟦end of the document⟧") ? A4 : l)));
  expect((await runAo(["save", file], {})).exit).toBe(0);
  editBody(file, () => [...lines]);
  const out = await runAo(["save", file, ...(track ? ["--track"] : [])], {});
  return { file, out };
}

/** A margin side's twips in `props` (a w:tblCellMar's or w:tcMar's markup), or null where it sets none. */
const side = (props: string | undefined, name: string): number | null => {
  const v = props === undefined ? undefined : new RegExp(`<w:${name} w:w="(\\d+)"`, "u").exec(props)?.[1];
  return v === undefined ? null : Number(v);
};

/** The style's id a table names and that style's w:tblCellMar in styles.xml, as markup. */
function styleMargins(file: string, tblPr: string): string | undefined {
  const id = /<w:tblStyle w:val="([^"]+)"/u.exec(tblPr)?.[1];
  if (id === undefined) return undefined;
  const styles = mainXml(file, "/word/styles.xml");
  const style = new RegExp(`<w:style [^>]*w:styleId="${id}"[^>]*>[\\s\\S]*?</w:style>`, "u").exec(styles)?.[0];
  return /<w:tblCellMar>[\s\S]*?<\/w:tblCellMar>/u.exec(style ?? "")?.[0];
}

/**
 * Each row of the document's first table as Word draws an exact one: its w:trHeight's w:val plus the largest bottom
 * padding of its cells, each cell's own w:tcMar over the table's w:tblCellMar over its style's, in twips.
 */
function drawnExact(file: string): number[] {
  const xml = mainXml(file);
  const table = /<w:tbl>[\s\S]*?<\/w:tbl>/u.exec(xml)?.[0] ?? "";
  const tblPr = /<w:tblPr>[\s\S]*?<\/w:tblPr>/u.exec(table)?.[0] ?? "";
  const own = /<w:tblCellMar>[\s\S]*?<\/w:tblCellMar>/u.exec(tblPr)?.[0];
  const below = side(own, "bottom") ?? side(styleMargins(file, tblPr), "bottom") ?? 0;
  return [...table.matchAll(/<w:tr>[\s\S]*?<\/w:tr>/gu)].map(([row]) => {
    const height = /<w:trHeight w:val="(\d+)" w:hRule="exact"\/>/u.exec(row)?.[1];
    const pads = [...row.matchAll(/<w:tcPr>[\s\S]*?<\/w:tcPr>/gu)].map(([tcPr]) => {
      const mar = /<w:tcMar>[\s\S]*?<\/w:tcMar>/u.exec(tcPr)?.[0];
      return side(mar, "bottom") ?? below;
    });
    return height === undefined ? -1 : Number(height) + Math.max(0, ...pads);
  });
}

describe("a new table's exact rows", () => {
  for (const track of [false, true]) {
    it(`draw as high as asked in Word, two labels of 143.5 mm${track ? ", tracked" : ""}`, async () => {
      const lines = [
        "[Table Grid · fixed columns · widths 565.8 pt · no header row · rows 143.5 mm] ⟦table⟧",
        "| Wren Talbot ¶ 9 Quill Row |",
        "| Moss Avery ¶ 3 Fen Court |",
        A4,
      ];
      const { file, out } = await made(lines, track);
      expect(out.text).not.toMatch(/Not saved|Not written/u);
      expect(out.exit).toBe(0);
      expect(drawnExact(file)).toEqual([8135, 8135]);
    });
  }

  it("draw as high as asked in Word, a new row's own height in a new table", async () => {
    const lines = ["Top.", "| Item | Note |", "[height 2 cm] | Wren Talbot | Here |", LETTER];
    const { file, out } = await made(lines, false);
    expect(out.text).not.toMatch(/Not saved|Not written/u);
    expect(out.exit).toBe(0);
    expect(drawnExact(file)).toEqual([-1, 1134]);
  });
});
