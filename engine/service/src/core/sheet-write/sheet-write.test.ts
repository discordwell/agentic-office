import { describe, expect, test } from "vitest";
import type { SheetEffect } from "@agentic-office/contracts";
import type {
  CellAt,
  DraftRev,
  OpId,
  PartName,
  SheetKey,
  XfIndex,
} from "@agentic-office/types";
import { partXml, replaceParts } from "../opc/index.ts";
import { readWorkbook } from "../sml/index.ts";
import { book, row, sheet, sheetData } from "../calc/fixtures/calc.fixture.ts";
import { layoutEdit } from "./layout.ts";
import {
  blankOrphanStrings,
  placeCells,
  StringTable,
  StyleWriter,
  verifySheetEffect,
  writeCells,
} from "./index.ts";

const at = (r: number, c: number): CellAt => ({ sheet: 1 as SheetKey, row: r, col: c });

describe("placing cells in a worksheet part", () => {
  test("a new cell goes into its row in column order, a new row into sheetData in row order, and dimension grows", () => {
    const b = sheet(
      [
        row(1, [
          ["A1", "<v>1</v>"],
          ["C1", "<v>3</v>"],
        ]),
        row(4, [["A4", "<v>4</v>"]]),
      ],
      {},
    );
    const read = partXml(b.doc, "/xl/worksheets/sheet1.xml");
    if (read === undefined || !read.ok) throw new Error("no sheet part");
    const t = read.xml.tokens;
    const text = placeCells(t, [
      { at: at(1, 2), text: '<c r="B1"><v>2</v></c>', src: null },
      { at: at(2, 1), text: '<c r="A2"><v>9</v></c>', src: null },
    ]);
    const out = text.reduceRight((s, x) => s.slice(0, x.from) + x.text + s.slice(x.to), t.source);
    expect(out).toContain(
      '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c><c r="C1"><v>3</v></c></row><row r="2"><c r="A2"><v>9</v></c></row><row r="4">',
    );
  });
});

describe("shared strings", () => {
  test("new text reuses an equal plain string and appends another; an orphan is blanked in place at the turn's end", () => {
    const b = book({
      sheets: [
        {
          name: "S",
          body: sheetData(
            row(1, [
              ["A1", "<v>0</v>", 't="s"'],
              ["B1", "<v>1</v>", 't="s"'],
            ]),
          ),
        },
      ],
      strings: ["keep", "secret"],
    });
    const strings = new StringTable(b.doc, b.model);
    const edits = writeCells(
      b.doc,
      b.model,
      [
        { at: at(1, 2), content: { kind: "text", s: "keep" } },
        { at: at(1, 3), content: { kind: "text", s: "new" } },
      ],
      strings,
    );
    const e = strings.edit();
    const r = replaceParts(b.doc, e === null ? edits : [...edits, e]);
    if (!r.ok) throw new Error(r.refusal.detail);
    const m = readWorkbook(r.doc);
    if (!m.ok) throw new Error(m.refusal.detail);
    const s = m.model.sheets[0];
    expect([s?.cells.get(1, 2)?.input, s?.cells.get(1, 3)?.input, m.model.strings.unique]).toEqual([
      { kind: "text", s: "keep" },
      { kind: "text", s: "new" },
      3,
    ]);
    const blank = blankOrphanStrings(b, { doc: r.doc, model: m.model });
    expect(
      blank !== null && "text" in blank
        ? [blank.text.includes("secret"), blank.text.includes("<si><t/></si>")]
        : null,
    ).toEqual([false, true]);
  });
});

const STYLES =
  '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>';

describe("append-only styles", () => {
  test("a format appends an xf, a font and a number format from 164, and asking again reuses them", () => {
    const b = book({ sheets: [{ name: "S", body: sheetData() }], styles: STYLES });
    const w = new StyleWriter(b.doc, b.model);
    const first = w.withProps(0 as XfIndex, { bold: true, numberFormat: "0.000%" });
    const second = w.withProps(0 as XfIndex, { bold: true, numberFormat: "0.000%" });
    const edit = w.edit();
    const text = edit !== null && "text" in edit ? edit.text : "";
    expect([
      first,
      second,
      text.includes('<numFmt numFmtId="164" formatCode="0.000%"/>'),
      text.includes('<cellXfs count="2">'),
    ]).toEqual([1, 1, true, true]);
  });

  test("bold and a fill colour land in the appended xf as a reader of the part sees them, and xf 0 keeps its own", () => {
    const b = book({ sheets: [{ name: "S", body: sheetData() }], styles: STYLES });
    const w = new StyleWriter(b.doc, b.model);
    const xf = w.withProps(0 as XfIndex, { bold: true, fill: "FFF2CC" });
    const edit = w.edit();
    if (edit === null) throw new Error("the format appended nothing");
    const r = replaceParts(b.doc, [edit]);
    if (!r.ok) throw new Error(r.refusal.detail);
    const m = readWorkbook(r.doc);
    if (!m.ok) throw new Error(m.refusal.detail);
    const look = (i: XfIndex) => {
      const c = m.model.styles.classOf(i);
      return { bold: c?.font.bold, italic: c?.font.italic, fill: c?.fill };
    };
    expect([look(xf), look(0 as XfIndex)]).toEqual([
      { bold: true, italic: false, fill: "FFF2CC" },
      { bold: false, italic: false, fill: null },
    ]);
  });
});

describe("the effect guard", () => {
  test("a declared cell that holds another value is a difference", () => {
    const b = sheet([row(1, [["A1", "<v>1</v>"]])]);
    const strings = new StringTable(b.doc, b.model);
    const r = replaceParts(
      b.doc,
      writeCells(b.doc, b.model, [{ at: at(1, 1), content: { kind: "number", n: 3 } }], strings),
    );
    if (!r.ok) throw new Error(r.refusal.detail);
    const m = readWorkbook(r.doc);
    if (!m.ok) throw new Error(m.refusal.detail);
    const effect: SheetEffect = {
      format: "xlsx",
      cells: [{ op: 1 as OpId, at: at(1, 1), input: { kind: "number", n: 2 }, xf: 0 as XfIndex }],
      coordinates: {
        draft: 1 as DraftRev,
        shifts: [],
        renames: [],
        added: [],
        removed: [],
        by: { principal: "user:t", kind: "agent", author: "T" },
      },
      recalculated: [],
      parts: ["/xl/worksheets/sheet1.xml" as PartName],
    };
    expect(
      verifySheetEffect(b, { doc: r.doc, model: m.model }, effect, new Map()).map((d) => d.what),
    ).toEqual(["declared_cell_differs"]);
  });
});

describe("column widths and frozen panes", () => {
  const PART = "/xl/worksheets/sheet1.xml" as PartName;
  const effect = (layout?: SheetEffect["layout"]): SheetEffect => ({
    format: "xlsx",
    cells: [],
    coordinates: {
      draft: 1 as DraftRev,
      shifts: [],
      renames: [],
      added: [],
      removed: [],
      by: { principal: "user:t", kind: "agent", author: "T" },
    },
    recalculated: [],
    parts: [PART],
    ...(layout === undefined ? {} : { layout }),
  });

  test("a width and a pane written read back, and the guard holds them to what the effect declared", () => {
    const b = sheet([row(1, [["A1", "<v>1</v>"]])]);
    const s = b.model.sheets[0];
    if (s === undefined) throw new Error("no sheet");
    const r = replaceParts(b.doc, [layoutEdit(b.doc, s, new Map([[2, 20]]), { rows: 1, cols: 0 })]);
    if (!r.ok) throw new Error(r.refusal.detail);
    const m = readWorkbook(r.doc);
    if (!m.ok) throw new Error(m.refusal.detail);
    const after = m.model.sheets[0];
    const reopened = { doc: r.doc, model: m.model };
    const declared = effect([
      { sheet: 1 as SheetKey, widths: [{ col: 2, width: 20 }], frozen: { rows: 1, cols: 0 } },
    ]);
    expect({
      width: after?.cols.get(2)?.size,
      frozen: after?.frozen,
      undeclared: verifySheetEffect(b, reopened, effect(), new Map()).map((d) => d.what),
      declared: verifySheetEffect(b, reopened, declared, new Map()).map((d) => d.what),
    }).toEqual({
      width: 20,
      frozen: { rows: 1, cols: 0 },
      undeclared: ["layout_differs", "layout_differs"],
      declared: [],
    });
  });
});
