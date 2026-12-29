// What is written into a worksheet, its words and its looks, and the check that nothing else came to be.
import { expect, test } from "vitest";
import type { SheetEffect } from "@agentic-office/contracts";
import type { CellAt, DraftRev, OpId, PartName, SheetKey, XfIndex } from "@agentic-office/types";
import { packagePart, replaceParts, type PartEdit } from "../opc/index.ts";
import { readWorkbook } from "../sml/index.ts";
import { book, row, sheet, sheetData, type Book } from "../calc/fixtures/calc.fixture.ts";
import { layoutEdit } from "./layout.ts";
import { blankOrphanStrings, placeCells, StringTable, StyleWriter, verifySheetEffect, writeCells } from "./index.ts";

const S = 1 as SheetKey, PART = "/xl/worksheets/sheet1.xml" as PartName;
const at = (r: number, c: number): CellAt => ({ sheet: S, row: r, col: c });
function written(b: Book, edits: readonly PartEdit[]): Book {
  const r = replaceParts(b.doc, edits);
  if (!r.ok) throw new Error(r.refusal.detail);
  const m = readWorkbook(r.doc);
  if (!m.ok) throw new Error(m.refusal.detail);
  return { doc: r.doc, model: m.model };
}

test("a new cell goes into its row by its column, and a new row between the others", () => {
  const b = sheet([row(1, [["A1", "<v>1</v>"], ["C1", "<v>3</v>"]]), row(4, [["A4", "<v>4</v>"]])]);
  const now = written(b, [placeCells(b.doc, b.model.sheets[0]!, [{ at: at(1, 2), text: '<c r="B1"><v>2</v></c>' }, { at: at(2, 1), text: '<c r="A2"><v>9</v></c>' }])]);
  expect(packagePart(now.doc, PART)?.xml?.text).toContain('<row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c><c r="C1"><v>3</v></c></row><row r="2"><c r="A2"><v>9</v></c></row><row r="4">');
});

test("words the workbook has are used again and others added, and words that no cell holds any more are taken out of the file", () => {
  const b = book({ sheets: [{ name: "S", body: sheetData(row(1, [["A1", "<v>0</v>", 't="s"'], ["B1", "<v>1</v>", 't="s"']])) }], strings: ["keep", "secret"] });
  const strings = new StringTable(b.doc, b.model);
  const cells = writeCells(b.doc, b.model, [{ at: at(1, 2), content: { kind: "text", s: "keep" } }, { at: at(1, 3), content: { kind: "text", s: "new" } }], strings);
  const now = written(b, [...cells, strings.edit()!]);
  expect([2, 3].map((c) => now.model.sheets[0]?.cells.get(1, c)?.input)).toEqual([{ kind: "text", s: "keep" }, { kind: "text", s: "new" }]);
  expect(now.model.strings.unique).toBe(3);
  const clean = blankOrphanStrings(b, now);
  expect(clean !== null && "text" in clean ? [clean.text.includes("secret"), clean.text.includes("<si><t/></si>")] : null).toEqual([false, true]);
});

test("a new look is added behind those of the workbook, once, and theirs stay as they were", () => {
  const styles = '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>';
  const b = book({ sheets: [{ name: "S", body: sheetData() }], styles });
  const w = new StyleWriter(b.doc, b.model);
  const asked = { bold: true, fill: "FFF2CC", numberFormat: "0.000%" };
  expect([w.withProps(0 as XfIndex, asked), w.withProps(0 as XfIndex, asked)]).toEqual([1, 1]);
  const { model } = written(b, [w.edit()!]);
  const look = (i: number) => [model.styles.classOf(i as XfIndex)?.font.bold, model.styles.classOf(i as XfIndex)?.fill, model.styles.xf(i as XfIndex)?.code];
  expect([look(1), look(0)]).toEqual([[true, "FFF2CC", "0.000%"], [false, null, "General"]]);
});

test("a cell or a width that came out otherwise than it was meant is seen before the file is written", () => {
  const by = { principal: "user:t", kind: "agent", author: "T" } as const;
  const effect = (more: Partial<SheetEffect>): SheetEffect => ({ format: "xlsx", cells: [], coordinates: { draft: 1 as DraftRev, shifts: [], renames: [], added: [], removed: [], by }, recalculated: [], parts: [PART], ...more });
  const b = sheet([row(1, [["A1", "<v>1</v>"]])]);
  const seen = (now: Book, more: Partial<SheetEffect>): string[] => verifySheetEffect(b, now, effect(more), new Map()).map((d) => d.what);

  const three = written(b, writeCells(b.doc, b.model, [{ at: at(1, 1), content: { kind: "number", n: 3 } }], new StringTable(b.doc, b.model)));
  const meant = (n: number): Partial<SheetEffect> => ({ cells: [{ op: 1 as OpId, at: at(1, 1), input: { kind: "number", n }, xf: 0 as XfIndex }] });
  expect([seen(three, meant(2)), seen(three, meant(3))]).toEqual([["declared_cell_differs"], []]);

  const wider = written(b, [layoutEdit(b.doc, b.model.sheets[0]!, new Map([[2, 20]]), { rows: 1, cols: 0 })]);
  expect([wider.model.sheets[0]?.cols.get(2)?.size, wider.model.sheets[0]?.frozen]).toEqual([20, { rows: 1, cols: 0 }]);
  expect(seen(wider, {})).toEqual(["layout_differs", "layout_differs"]);
  expect(seen(wider, { layout: [{ sheet: S, widths: [{ col: 2, width: 20 }], frozen: { rows: 1, cols: 0 } }] })).toEqual([]);
});
