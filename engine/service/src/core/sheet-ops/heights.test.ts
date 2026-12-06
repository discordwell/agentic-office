// Wrapped text shows whole, not as one clipped line. A batch that leaves wrapped text needing more lines than its row
// shows makes the row as tall as those lines: 15 pt a line at Calibri 11, Excel's default row. Excel fits a row
// stored with no customHeight again when it opens the file and leaves merged cells out, drawing it at one line, so a
// merged block's row is stored with customHeight.
import { describe, expect, test } from "vitest";
import type { CellAt, SheetKey } from "@agentic-office/types";
import { layoutEdit } from "../sheet-write/layout.ts";
import { model, openBook, row, sheetData, type BookSpec } from "../sml/fixtures/book.fixture.ts";
import { planLayout } from "./layout.ts";

const STYLES =
  '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
  '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
  '<borders count="1"><border/></borders>' +
  '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
  '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
  '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment wrapText="1"/></xf></cellXfs>';

const s = (ref: string, text: string, xf = 1): [string, string, string] => [
  ref,
  `<is><t xml:space="preserve">${text}</t></is>`,
  `t="inlineStr" s="${xf}"`,
];

const SPEC: BookSpec = {
  styles: STYLES,
  sheets: [
    {
      name: "Notes",
      body: `<cols><col min="1" max="1" width="8" customWidth="1"/><col min="2" max="6" width="10" customWidth="1"/></cols>${sheetData(
        row(1, [s("A1", "Alpha Bravo Delta")]),
        row(3, [s("B3", "First line&#10;Second line")]),
        row(5, [["C5", "<f>A1</f><v>One&#10;Two&#10;Three&#10;Four</v>", 't="str" s="1"']]),
        row(7, [s("A7", "Short")]),
        row(9, [s("A9", "Alpha Bravo")], 'ht="60" customHeight="1"'),
        row(11, [s("A11", "Alpha Bravo Delta", 0)]),
        row(13, [["C13", '<f>"Alpha"&amp;"&#10;Bravo"&amp;"&#10;Delta"</f>', 's="1"']]),
      )}<mergeCells count="1"><mergeCell ref="B3:F3"/></mergeCells>`,
    },
  ],
};
const BOOK = model(SPEC);

const at = (r: number, c: number): CellAt => ({ sheet: 1 as SheetKey, row: r, col: c });
const rowTag = (xml: string, r: number): string =>
  new RegExp(`<row\\b[^>]*\\br="${r}"[^>]*>`, "u").exec(xml)?.[0] ?? "";

describe("rows hold the wrapped text a batch leaves", () => {
  test("a row is made as tall as the lines its wrapped text takes: written, across a merge, given by a formula, or by one Excel computes on open", () => {
    const plans = planLayout(BOOK, {
      widths: [],
      freezes: [],
      prints: [],
      shown: [at(1, 1), at(3, 2), at(5, 3), at(7, 1), at(9, 1), at(11, 1), at(13, 3)],
    });
    expect(plans.map((p) => p.heights)).toEqual([
      [
        { row: 1, from: null, to: 45, custom: false },
        { row: 3, from: null, to: 30, custom: true },
        { row: 5, from: null, to: 60, custom: false },
        { row: 13, from: null, to: 45, custom: false },
      ],
    ]);
  });

  test("a merged block's row keeps its height in Excel: it is stored with customHeight, a single cell's row without", () => {
    const plans = planLayout(BOOK, {
      widths: [],
      freezes: [],
      prints: [],
      shown: [at(1, 1), at(3, 2)],
    });
    const sheet = BOOK.sheets[0];
    if (sheet === undefined) throw new Error("no sheet");
    const heights = new Map((plans[0]?.heights ?? []).map((r) => [r.row, r]));
    const edit = layoutEdit(openBook(SPEC), sheet, new Map(), undefined, heights);
    const xml = "text" in edit ? edit.text : "";
    const [single, merged] = [rowTag(xml, 1), rowTag(xml, 3)];
    expect({
      single: [single.includes('ht="45"'), single.includes("customHeight")],
      merged: [merged.includes('ht="30"'), merged.includes('customHeight="1"')],
    }).toEqual({ single: [true, false], merged: [true, true] });
  });
});
