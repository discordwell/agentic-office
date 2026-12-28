import { describe, expect, test } from "vitest";
import type { SheetKey } from "@agentic-office/types";
import { model, openBook, row, sheetData } from "./fixtures/book.fixture.ts";
import { readWorkbook } from "./read.ts";

const S1 = 1 as SheetKey;

function cell(m: ReturnType<typeof model>, r: number, c: number, sheet = 0) {
  const got = m.sheets[sheet]?.cells.get(r, c);
  if (got === undefined) throw new Error(`no cell at ${r},${c}`);
  return got;
}

describe("cell values as the cell types of ECMA-376 18.18.11 hold them", () => {
  const m = model({
    strings: ["Alpha", "Beta"],
    sheets: [
      {
        name: "Data",
        body: sheetData(
          row(1, [
            ["A1", "<v>1</v>", 't="s"'],
            ["B1", "<v>2.5</v>"],
            ["C1", "<v>1</v>", 't="b"'],
            ["D1", "<v>#DIV/0!</v>", 't="e"'],
            ["E1", "<is><t>inline</t></is>", 't="inlineStr"'],
            ["F1", '<f>A1&amp;"x"</f><v>Betax</v>', 't="str"'],
            ["G1", "<v>2020-01-01T00:00:00</v>", 't="d"'],
          ]),
          row(2, [["A2", "", 's="0"']]),
        ),
      },
    ],
  });

  test("a shared string reads its text, a number its value, a boolean and an error theirs", () => {
    expect(cell(m, 1, 1).cached).toEqual({ kind: "text", s: "Beta" });
    expect(cell(m, 1, 2).input).toEqual({ kind: "number", n: 2.5 });
    expect(cell(m, 1, 3).cached).toEqual({ kind: "bool", b: true });
    expect(cell(m, 1, 4).cached).toEqual({ kind: "error", e: "#DIV/0!" });
    expect(cell(m, 1, 5).input).toEqual({ kind: "text", s: "inline" });
  });

  test("a formula's input is what the formula bar shows and its cached value is <v>", () => {
    const f = cell(m, 1, 6);
    expect(f.input).toEqual({ kind: "formula", text: '=A1&"x"' });
    expect(f.cached).toEqual({ kind: "text", s: "Betax" });
    expect(f.formula?.storage).toBe("plain");
  });

  test('a t="d" date is the serial of the 1900 system: 2020-01-01 is 43831', () => {
    expect(cell(m, 1, 7).cached).toEqual({ kind: "number", n: 43831 });
  });

  test("a styled empty cell is in the store and outside the used range", () => {
    expect(cell(m, 2, 1).input).toEqual({ kind: "empty" });
    expect(m.sheets[0]?.used).toEqual({ sheet: S1, top: 1, left: 1, bottom: 1, right: 7 });
  });
});

describe("rows and cells without r follow the one before (CT_Row and CT_Cell make r optional)", () => {
  const m = model({
    sheets: [
      {
        name: "S",
        body: '<sheetData><row><c><v>1</v></c><c><v>2</v></c></row><row><c r="C2"><v>3</v></c><c><v>4</v></c></row></sheetData>',
      },
    ],
  });
  test("cells land at A1, B1, C2 and D2", () => {
    expect(
      [
        [1, 1],
        [1, 2],
        [2, 3],
        [2, 4],
      ].map(([r, c]) => cell(m, r ?? 0, c ?? 0).cached),
    ).toEqual([1, 2, 3, 4].map((n) => ({ kind: "number", n })));
  });
});

describe("the used range comes from the cells, not from <dimension>", () => {
  const m = model({
    sheets: [
      { name: "S", body: `<dimension ref="A1:Z100"/>${sheetData(row(3, [["B3", "<v>1</v>"]]))}` },
    ],
  });
  test("a dimension of A1:Z100 over one cell at B3 gives B3", () => {
    expect(m.sheets[0]?.used).toEqual({ sheet: S1, top: 3, left: 2, bottom: 3, right: 2 });
  });
});

describe("shared formulas: a follower reads its master's formula translated to its own cell", () => {
  const m = model({
    sheets: [
      {
        name: "S",
        body: sheetData(
          row(2, [["G2", '<f t="shared" ref="G2:G4" si="0">-1*B2</f><v>-1</v>']]),
          row(3, [["G3", '<f t="shared" si="0"/><v>-2</v>']]),
          row(4, [["G4", '<f t="shared" si="0"/><v>-3</v>']]),
        ),
      },
    ],
  });
  test("G4 holds -1*B4, shares one relative form with its master, and names the master's ref", () => {
    const g4 = cell(m, 4, 7);
    expect(g4.input).toEqual({ kind: "formula", text: "=-1*B4" });
    expect(g4.formula?.storage).toBe("shared_follower");
    expect(g4.formula?.relative).toBe(cell(m, 2, 7).formula?.relative);
    expect(g4.formula?.shared).toEqual({
      si: 0,
      ref: { sheet: S1, top: 2, left: 7, bottom: 4, right: 7 },
    });
  });
});

describe("arrays, spills and data tables make read-only roles", () => {
  const m = model({
    parts: {
      "xl/metadata.xml": {
        contentType:
          "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml",
        text: '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="1"><metadataType name="XLDAPR"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>',
      },
    },
    bookRels: [{ id: "rIdMeta", type: "sheetMetadata", target: "metadata.xml" }],
    sheets: [
      {
        name: "S",
        body: sheetData(
          row(2, [
            [
              "C2",
              '<f t="array" ref="C2:D2">_xlfn.XLOOKUP(B2,B5:B14,C5:D14)</f><v>Dianne</v>',
              't="str" cm="1"',
            ],
            ["D2", "<v>Finance</v>", 't="str"'],
            ["F2", '<f t="array" ref="F2:F3">A1:A2*2</f><v>2</v>'],
          ]),
          row(3, [["F3", "<v>4</v>"]]),
          row(5, [
            ["B5", '<f t="dataTable" ref="B5:C6" dt2D="1" dtr="1" r1="A1" r2="A2"/><v>7</v>'],
            ["C6", "<v>8</v>"],
          ]),
        ),
      },
    ],
  });

  test("a dynamic array over two cells is a spill anchor with a spill member holding no input", () => {
    expect(cell(m, 2, 3).role).toBe("spill_anchor");
    expect(cell(m, 2, 3).formula?.storage).toBe("dynamic_array");
    expect(cell(m, 2, 3).input).toEqual({ kind: "formula", text: "=XLOOKUP(B2,B5:B14,C5:D14)" });
    expect(cell(m, 2, 4).role).toBe("spill_member");
    expect(cell(m, 2, 4).input).toEqual({ kind: "empty" });
    expect(cell(m, 2, 4).cached).toEqual({ kind: "text", s: "Finance" });
  });

  test("a legacy array over two cells is an array master and an array member", () => {
    expect([cell(m, 2, 6).role, cell(m, 3, 6).role]).toEqual(["array_master", "array_member"]);
  });

  test("a data table's cells are data-table members, and its master names r1 and r2", () => {
    expect([cell(m, 5, 2).role, cell(m, 6, 3).role]).toEqual([
      "data_table_member",
      "data_table_member",
    ]);
    expect(cell(m, 5, 2).formula?.dataTable).toEqual({
      ref: { sheet: S1, top: 5, left: 2, bottom: 6, right: 3 },
      r1: { sheet: S1, row: 1, col: 1 },
      r2: { sheet: S1, row: 2, col: 1 },
    });
    expect(cell(m, 5, 2).input).toEqual({ kind: "formula", text: "=TABLE(A1,A2)" });
  });
});

describe("a formula the tokenizer cannot read, and one that names a sheet the workbook lacks", () => {
  const m = model({
    sheets: [
      {
        name: "S",
        body: sheetData(
          row(1, [
            ["A1", "<f>SUM(Missing!A1:A2)</f><v>0</v>"],
            ["B1", "<f>SUM((</f><v>0</v>"],
          ]),
        ),
      },
    ],
  });
  test("the first is unparsed and read as indirect, so no static graph claims to know its inputs; the second reads nothing there", () => {
    expect([cell(m, 1, 2).formula?.parsed, cell(m, 1, 2).formula?.volatile]).toEqual([false, "indirect"]);
    expect(cell(m, 1, 1).formula).toMatchObject({ parsed: true, refs: [], volatile: "none" });
  });
});

describe("sheets: tab order, keys, kinds, visibility, protection and frozen panes", () => {
  const m = model({
    sheets: [
      {
        name: "Front",
        sheetId: 7,
        body: `<sheetViews><sheetView workbookViewId="0"><pane xSplit="1" ySplit="3" topLeftCell="B4" state="frozen"/></sheetView></sheetViews>${sheetData()}<sheetProtection sheet="1"/>`,
      },
      { name: "Back", sheetId: 2, state: "veryHidden", body: sheetData() },
    ],
  });
  test("keys are sheetId, not position, and state, protection and panes are read", () => {
    expect(m.sheets.map((s) => [s.name, s.key, s.kind, s.state])).toEqual([
      ["Front", 7, "worksheet", "visible"],
      ["Back", 2, "worksheet", "veryHidden"],
    ]);
    expect(m.sheets[0]?.protected).toBe(true);
    expect(m.sheets[0]?.frozen).toEqual({ rows: 3, cols: 1 });
    expect(m.sheets[1]?.frozen).toBeNull();
  });
});

describe("rows and columns keep their hidden state, outline, style and size", () => {
  const m = model({
    sheets: [
      {
        name: "S",
        body: `<cols><col min="2" max="4" width="12.5" hidden="1" style="3"/></cols>${sheetData(row(5, [["A5", "<v>1</v>"]], 'ht="30" customHeight="1" hidden="1" outlineLevel="2" s="4" customFormat="1"'))}`,
      },
    ],
  });
  test("columns B to D expand from one <col>, and row 5 keeps its properties", () => {
    const s = m.sheets[0];
    expect([...(s?.cols.keys() ?? [])]).toEqual([2, 3, 4]);
    expect(s?.cols.get(3)).toEqual({ hidden: true, outline: 0, xf: 3, size: 12.5 });
    expect(s?.rows.get(5)).toEqual({ hidden: true, outline: 2, xf: 4, size: 30 });
  });
});

describe("merges, autofilter and hyperlinks", () => {
  const m = model({
    sheets: [
      {
        name: "S",
        body: `${sheetData(row(1, [["A1", "<v>1</v>"]]))}<autoFilter ref="A1:C9"/><mergeCells count="1"><mergeCell ref="A1:B2"/></mergeCells><hyperlinks><hyperlink ref="C3" r:id="rIdL"/><hyperlink ref="D4" location="S!A1"/></hyperlinks>`,
        rels: [{ id: "rIdL", type: "hyperlink", target: "https://example.org/", external: true }],
      },
    ],
  });
  test("each is read with its range, an external link with its target", () => {
    const s = m.sheets[0];
    expect(s?.merges).toEqual([{ sheet: S1, top: 1, left: 1, bottom: 2, right: 2 }]);
    expect(s?.autoFilter).toEqual({ sheet: S1, top: 1, left: 1, bottom: 9, right: 3 });
    expect(s?.hyperlinks).toEqual([
      {
        at: { sheet: S1, top: 3, left: 3, bottom: 3, right: 3 },
        target: "https://example.org/",
        external: true,
      },
      { at: { sheet: S1, top: 4, left: 4, bottom: 4, right: 4 }, target: "S!A1", external: false },
    ]);
  });
});

describe("defined names", () => {
  const m = model({
    sheets: [
      { name: "Rates", body: sheetData() },
      { name: "Other", body: sheetData() },
    ],
    names:
      '<definedName name="Growth">Rates!$B$2</definedName><definedName name="_xlnm.Print_Area" localSheetId="1">Other!$A$1:$C$9</definedName><definedName name="Secret" hidden="1">Rates!$Z$1</definedName>',
  });
  test("scope is the sheet localSheetId counts, builtins are named, and refs are read", () => {
    expect(m.names.map((n) => [n.name, n.scope, n.builtin, n.hidden])).toEqual([
      ["Growth", null, null, false],
      ["_xlnm.Print_Area", 2, "print_area", false],
      ["Secret", null, null, true],
    ]);
    expect(m.names[0]?.refs[0]).toMatchObject({
      kind: "cell",
      sheet: 1,
      range: { top: 2, left: 2, bottom: 2, right: 2 },
    });
  });
});

describe("sheets the package cannot place, and workbooks that are not SpreadsheetML", () => {
  test("a <sheet> whose r:id names no relationship (60825.xlsx's Module) is an empty macro sheet with no part", () => {
    const m = model({
      sheets: [{ name: "S", body: sheetData() }],
      unplaced: '<sheet name="Module" sheetId="2" r:id=""/>',
    });
    expect(m.sheets.map((s) => [s.name, s.kind, s.part, s.cells.count])).toEqual([
      ["S", "worksheet", "/xl/worksheets/sheet1.xml", 0],
      ["Module", "macrosheet", null, 0],
    ]);
  });

  test("a workbook in Office 2007's beta namespace is refused as unsupported_main_part", () => {
    const r = readWorkbook(
      openBook({
        sheets: [{ name: "S", body: sheetData() }],
        namespace: "http://schemas.microsoft.com/office/excel/2006/2",
      }),
    );
    expect(r.ok ? "read" : r.refusal.reason).toBe("unsupported_main_part");
  });
});

describe("a sheet part that is not well formed refuses the read", () => {
  test("with xml_malformed, naming the part", () => {
    const r = readWorkbook(
      openBook({ sheets: [{ name: "S", body: "<sheetData><row></sheetData>" }] }),
    );
    expect(r.ok ? "read" : r.refusal.reason).toBe("xml_malformed");
    expect(r.ok ? "" : r.refusal.detail).toContain("/xl/worksheets/sheet1.xml");
  });
});
