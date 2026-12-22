// Where a table's words are drawn, as its line says it near a slide's edge: a row declared lower than its text grows,
// and a cell's words stand by the cell's anchor in the rows as they are drawn, so words at the foot of a cell are never
// said to stand above their table.
import { afterEach, describe, expect, it } from "vitest";
import { removeCopies } from "./testing/files.ts";
import { said, withShapes } from "./testing/planted-deck.ts";

afterEach(removeCopies);

const emu = (inches: number): number => Math.round(inches * 914_400);
const para = (words: string): string =>
  words === ""
    ? '<a:p><a:endParaRPr lang="en-US" sz="1800"/></a:p>'
    : `<a:p><a:r><a:rPr lang="en-US" sz="1800"/><a:t>${words}</a:t></a:r></a:p>`;
const cell = (words: readonly string[], anchor: string, more = ""): string =>
  `<a:tc${more}><a:txBody><a:bodyPr/><a:lstStyle/>${words.map(para).join("")}</a:txBody><a:tcPr anchor="${anchor}"/></a:tc>`;
const row = (h: number, cells: string): string => `<a:tr h="${emu(h)}">${cells}</a:tr>`;

/** A table 0.10 in from the left edge, its top at 2.00 in, so its line says where its words are drawn. */
const table = (columns: number, height: number, rows: string): string =>
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="41" name="Moorings"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${emu(0.1)}" y="${emu(2)}"/><a:ext cx="${emu(3 * columns)}" cy="${emu(height)}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid>${`<a:gridCol w="${emu(3)}"/>`.repeat(columns)}</a:tblGrid>${rows}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;

/** The top and height of the words the table's line says, in inches. */
async function drawn(shape: string): Promise<{ y: number; h: number }> {
  const line = said(await withShapes(shape));
  const m = /table [^\n]* words drawn at x [\d.]+ y (-?[\d.]+) w [\d.]+ h ([\d.]+), /u.exec(line);
  if (m === null) throw new Error(`the table's line says no place of its words: ${line}`);
  return { y: Number(m[1]), h: Number(m[2]) };
}

describe("the words of a table near an edge", () => {
  it("stand at the foot of a row grown past the height it declares, under the cell's empty lines", async () => {
    const at = await drawn(table(1, 0.4, row(0.4, cell(["", "", "", "", "Moorings let"], "b"))));
    // Five lines of 18 pt are 1.5 in high, so the row runs from 2.00 to 3.60 in; its words are the last line.
    expect(at.y).toBeGreaterThan(3.1);
    expect(at.y + at.h).toBeCloseTo(3.55, 1);
  });

  it("stand in the middle of a row that another cell made taller", async () => {
    const tall = cell(["", "", "", "", ""], "t");
    const at = await drawn(table(2, 0.4, row(0.4, cell(["Moorings let"], "ctr") + tall)));
    expect(at.y + at.h / 2).toBeCloseTo(2.8, 1);
  });

  it("stand in the middle of the rows their cell spans", async () => {
    const under = row(1, cell([""], "t", ' vMerge="1"') + cell([""], "t"));
    const first = row(1, cell(["Moorings let"], "ctr", ' rowSpan="3"') + cell([""], "t"));
    const at = await drawn(table(2, 3, first + under + under));
    expect(at.y + at.h / 2).toBeCloseTo(3.5, 1);
  });
});
