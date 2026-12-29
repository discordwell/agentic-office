import { expect, test } from "vitest";
import type { SheetKey } from "@agentic-office/types";
import { model, openBook, row, sheetData } from "./fixtures/book.fixture.ts";
import { readWorkbook } from "./read.ts";

const S1 = 1 as SheetKey;
type Model = ReturnType<typeof model>;
const sheet = (body: string, more: object = {}): Model => model({ sheets: [{ name: "S", body, ...more }] });
function cell(m: Model, r: number, c: number) {
  const got = m.sheets[0]?.cells.get(r, c);
  if (got === undefined) throw new Error(`no cell at ${r},${c}`);
  return got;
}

test("a cell holds what its type says, a formula what a person typed and what it came to", () => {
  const cells = row(1, [
    ["A1", "<v>1</v>", 't="s"'], ["B1", "<v>2.5</v>"], ["C1", "<v>1</v>", 't="b"'], ["D1", "<v>#DIV/0!</v>", 't="e"'], ["E1", "<is><t>inline</t></is>", 't="inlineStr"'],
    ["F1", '<f>A1&amp;"x"</f><v>Betax</v>', 't="str"'], ["G1", "<v>2020-01-01T00:00:00</v>", 't="d"'],
  ]);
  const m = model({ strings: ["Alpha", "Beta"], sheets: [{ name: "Data", body: `<dimension ref="A1:Z100"/>${sheetData(cells, row(2, [["A2", "", 's="0"']]))}` }] });
  expect([1, 2, 3, 4, 5, 6, 7].map((c) => cell(m, 1, c).cached)).toEqual([
    { kind: "text", s: "Beta" }, { kind: "number", n: 2.5 }, { kind: "bool", b: true }, { kind: "error", e: "#DIV/0!" }, { kind: "text", s: "inline" }, { kind: "text", s: "Betax" }, { kind: "number", n: 43831 },
  ]);
  expect(cell(m, 1, 6)).toMatchObject({ input: { kind: "formula", text: '=A1&"x"' }, formula: { storage: "plain" } });
  expect(cell(m, 2, 1).input).toEqual({ kind: "empty" });
  // Where the cells are is told by the cells, not by what the file says of itself.
  expect(m.sheets[0]?.used).toEqual({ sheet: S1, top: 1, left: 1, bottom: 1, right: 7 });
});

test("rows and cells that give no address follow the one before", () => {
  const m = sheet('<sheetData><row><c><v>1</v></c><c><v>2</v></c></row><row><c r="C2"><v>3</v></c><c><v>4</v></c></row></sheetData>');
  expect([cell(m, 1, 1), cell(m, 1, 2), cell(m, 2, 3), cell(m, 2, 4)].map((c) => c.cached)).toEqual([1, 2, 3, 4].map((n) => ({ kind: "number", n })));
});

test("a cell of a formula that several share has it as it reads from there", () => {
  const follower = (r: number) => row(r, [[`G${r}`, '<f t="shared" si="0"/><v>0</v>']]);
  const m = sheet(sheetData(row(2, [["G2", '<f t="shared" ref="G2:G4" si="0">-1*B2</f><v>-1</v>']]), follower(3), follower(4)));
  expect(cell(m, 4, 7)).toMatchObject({ input: { text: "=-1*B4" }, formula: { storage: "shared_follower", shared: { si: 0, ref: { top: 2, bottom: 4 } } } });
  expect(cell(m, 4, 7).formula?.relative).toBe(cell(m, 2, 7).formula?.relative);
});

test("the cells that a formula fills beside its own are told from those somebody typed", () => {
  const dynamic = '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="1"><metadataType name="XLDAPR"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>';
  const spill = '<f t="array" ref="C2:D2">_xlfn.XLOOKUP(B2,B5:B14,C5:D14)</f><v>Dianne</v>';
  const m = model({
    parts: { "xl/metadata.xml": { contentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml", text: dynamic } },
    bookRels: [{ id: "rIdMeta", type: "sheetMetadata", target: "metadata.xml" }],
    sheets: [{
      name: "S",
      body: sheetData(
        row(2, [["C2", spill, 't="str" cm="1"'], ["D2", "<v>Finance</v>", 't="str"'], ["F2", '<f t="array" ref="F2:F3">A1:A2*2</f><v>2</v>']]),
        row(3, [["F3", "<v>4</v>"]]),
        row(5, [["B5", '<f t="dataTable" ref="B5:C6" dt2D="1" dtr="1" r1="A1" r2="A2"/><v>7</v>'], ["C6", "<v>8</v>"]]),
      ),
    }],
  });
  expect(cell(m, 2, 3)).toMatchObject({ role: "spill_anchor", input: { text: "=XLOOKUP(B2,B5:B14,C5:D14)" }, formula: { storage: "dynamic_array" } });
  expect(cell(m, 2, 4)).toMatchObject({ role: "spill_member", input: { kind: "empty" }, cached: { s: "Finance" } });
  expect([cell(m, 2, 6).role, cell(m, 3, 6).role]).toEqual(["array_master", "array_member"]);
  expect([cell(m, 5, 2).role, cell(m, 6, 3).role]).toEqual(["data_table_member", "data_table_member"]);
  expect(cell(m, 5, 2)).toMatchObject({ input: { text: "=TABLE(A1,A2)" }, formula: { dataTable: { r1: { row: 1, col: 1 }, r2: { row: 2, col: 1 } } } });
});

test("a sheet's place, names, sizes, hidden lines, merged cells, filter and links are read", () => {
  const views = '<sheetViews><sheetView workbookViewId="0"><pane xSplit="1" ySplit="3" topLeftCell="B4" state="frozen"/></sheetView></sheetViews><cols><col min="2" max="4" width="12.5" hidden="1" style="3"/></cols>';
  const tail = '<sheetProtection sheet="1"/><autoFilter ref="A1:C9"/><mergeCells count="1"><mergeCell ref="A1:B2"/></mergeCells><hyperlinks><hyperlink ref="C3" r:id="rIdL"/><hyperlink ref="D4" location="Back!A1"/></hyperlinks>';
  const m = model({
    sheets: [
      { name: "Front", sheetId: 7, body: `${views}${sheetData(row(5, [["A5", "<v>1</v>"]], 'ht="30" customHeight="1" hidden="1" outlineLevel="2" s="4" customFormat="1"'))}${tail}`, rels: [{ id: "rIdL", type: "hyperlink", target: "https://example.org/", external: true }] },
      { name: "Back", sheetId: 2, state: "veryHidden", body: sheetData() },
    ],
    unplaced: '<sheet name="Module" sheetId="3" r:id=""/>',
    names: '<definedName name="Growth">Front!$B$2</definedName><definedName name="_xlnm.Print_Area" localSheetId="1">Back!$A$1:$C$9</definedName><definedName name="Secret" hidden="1">Front!$Z$1</definedName>',
  });
  // A sheet that the file gives no part is there, and holds nothing.
  expect(m.sheets.map((s) => [s.name, s.key, s.kind, s.state])).toEqual([["Front", 7, "worksheet", "visible"], ["Back", 2, "worksheet", "veryHidden"], ["Module", 3, "macrosheet", "visible"]]);
  const s = m.sheets[0];
  expect(s).toMatchObject({ protected: true, frozen: { rows: 3, cols: 1 }, merges: [{ top: 1, left: 1, bottom: 2, right: 2 }], autoFilter: { top: 1, left: 1, bottom: 9, right: 3 } });
  expect([...(s?.cols.keys() ?? [])]).toEqual([2, 3, 4]);
  expect([s?.cols.get(3), s?.rows.get(5)]).toEqual([{ hidden: true, outline: 0, xf: 3, size: 12.5 }, { hidden: true, outline: 2, xf: 4, size: 30 }]);
  expect(s?.hyperlinks).toMatchObject([{ at: { top: 3, left: 3 }, target: "https://example.org/", external: true }, { at: { top: 4, left: 4 }, target: "Back!A1", external: false }]);
  expect(m.names.map((n) => [n.name, n.scope, n.builtin, n.hidden])).toEqual([["Growth", null, null, false], ["_xlnm.Print_Area", 2, "print_area", false], ["Secret", null, null, true]]);
  expect(m.names[0]?.refs[0]).toMatchObject({ kind: "cell", sheet: 7, range: { top: 2, left: 2 } });
});

test("a formula that cannot be read is kept and may read any cell; one that names a sheet that is not there reads nothing", () => {
  const m = sheet(sheetData(row(1, [["A1", "<f>SUM(Missing!A1:A2)</f><v>0</v>"], ["B1", "<f>SUM((</f><v>0</v>"]])));
  expect([cell(m, 1, 1).formula, cell(m, 1, 2).formula]).toMatchObject([{ parsed: true, refs: [], volatile: "none" }, { parsed: false, volatile: "indirect" }]);
});

test("a workbook of a kind that is not read, and one with a sheet whose XML breaks off, is refused", () => {
  const refusal = (spec: Parameters<typeof openBook>[0]): string => {
    const r = readWorkbook(openBook(spec));
    return r.ok ? "read" : r.refusal.reason;
  };
  expect(refusal({ sheets: [{ name: "S", body: sheetData() }], namespace: "http://schemas.microsoft.com/office/excel/2006/2" })).toBe("unsupported_main_part");
  expect(refusal({ sheets: [{ name: "S", body: "<sheetData><row></sheetData>" }] })).toBe("xml_malformed");
});
