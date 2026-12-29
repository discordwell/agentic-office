// The parts of a workbook that ao keeps as they are: the cells that each reads and stands on, and whether it goes along when lines move.
import { expect, test } from "vitest";
import type { SheetKey } from "@agentic-office/types";
import { model, row, sheetData, type BookSpec } from "./fixtures/book.fixture.ts";
import type { WorkbookModel } from "./model.ts";

const [DATA, PIVOT] = [1, 2] as SheetKey[] as [SheetKey, SheetKey];
const NS = { sml: "http://schemas.openxmlformats.org/spreadsheetml/2006/main", c: "http://schemas.openxmlformats.org/drawingml/2006/chart", xdr: "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing", r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships" };
const CT = "application/vnd.openxmlformats-officedocument";
const area = (sheet: SheetKey, top: number, left: number, bottom: number, right: number) => ({ sheet, range: { top, left, bottom, right } });
const corner = (tag: string, col: number, r: number): string => `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
const kept = (m: WorkbookModel, part: string): unknown => m.kept.find((x) => x.part === part) ?? m.kept.map((x) => x.part);

test("a drawing stands on the cells its corners name, and a chart reads those of its figures, through a name too", () => {
  const box = `<xdr:twoCellAnchor>${corner("from", 0, 0)}${corner("to", 8, 15)}<xdr:graphicFrame/><xdr:clientData/></xdr:twoCellAnchor><xdr:oneCellAnchor>${corner("from", 3, 2)}<xdr:ext cx="1" cy="1"/><xdr:sp textlink="$B$2"/><xdr:clientData/></xdr:oneCellAnchor><xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="1" cy="1"/><xdr:clientData/></xdr:absoluteAnchor>`;
  const figures = ["Data!$A$1:$A$6", "Data!Prices", "Gone!$A$1:$A$3"].map((f) => `<c:ser><c:val><c:numRef><c:f>${f}</c:f></c:numRef></c:val></c:ser>`).join("");
  const m = model({
    names: '<definedName name="Prices" localSheetId="0">Data!$C$2:$C$9</definedName>',
    sheets: [{ name: "Data", body: `${sheetData(row(1, [["A1", "<v>1</v>"]]))}<drawing r:id="rIdD"/>`, rels: [{ id: "rIdD", type: "drawing", target: "../drawings/drawing1.xml" }] }],
    parts: {
      "xl/drawings/drawing1.xml": { contentType: `${CT}.drawing+xml`, text: `<xdr:wsDr xmlns:xdr="${NS.xdr}">${box}</xdr:wsDr>`, rels: [{ id: "rIdC", type: "chart", target: "../charts/chart1.xml" }] },
      "xl/charts/chart1.xml": { contentType: `${CT}.drawingml.chart+xml`, text: `<c:chartSpace xmlns:c="${NS.c}"><c:chart><c:plotArea><c:barChart>${figures}</c:barChart></c:plotArea></c:chart></c:chartSpace>` },
    },
  });
  expect(kept(m, "/xl/drawings/drawing1.xml")).toMatchObject({ kind: "drawing", sheet: DATA, scan: "complete", shifts: "yes", reads: [area(DATA, 1, 1, 16, 9), area(DATA, 3, 4, 3, 4), area(DATA, 2, 2, 2, 2)] });
  expect(kept(m, "/xl/charts/chart1.xml")).toMatchObject({ kind: "chart", sheet: DATA, scan: "complete", shifts: "yes", reads: [area(DATA, 1, 1, 6, 1), area(DATA, 2, 3, 9, 3)] });
});

test("a note stands by its cell and goes along; a check box reads the cell it is linked to and does not", () => {
  const drawn = (body: string): BookSpec => ({
    sheets: [{ name: "Data", body: `${sheetData()}<legacyDrawing r:id="rIdV"/>`, rels: [{ id: "rIdV", type: "vmlDrawing", target: "../drawings/vmlDrawing1.vml" }] }],
    parts: { "xl/drawings/vmlDrawing1.vml": { contentType: `${CT}.vmlDrawing`, text: `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shape><x:ClientData ${body}</x:ClientData><br></v:shape></xml>` } },
  });
  const read = (body: string): unknown => kept(model(drawn(body)), "/xl/drawings/vmlDrawing1.vml");
  expect(read('ObjectType="Note"><x:Anchor>3, 15, 0, 10, 5, 31, 4, 9</x:Anchor><x:Row>1</x:Row><x:Column>2</x:Column>')).toMatchObject({ kind: "vml", scan: "complete", shifts: "yes", reads: [area(DATA, 2, 3, 2, 3), area(DATA, 1, 4, 5, 6)] });
  expect(read('ObjectType="Checkbox"><x:Anchor>1, 0, 6, 0, 2, 0, 7, 0</x:Anchor><x:FmlaLink>$E$5</x:FmlaLink>')).toMatchObject({ shifts: "no", reads: expect.arrayContaining([area(DATA, 5, 5, 5, 5)]) });
});

test("a pivot table stands on its cells, which are not to be written, and reads the list it counts", () => {
  const cache = { type: "pivotCacheDefinition", target: "pivotCache/pivotCacheDefinition1.xml" };
  const m = model({
    sheets: [
      { name: "Data", body: sheetData(row(1, [["A1", "<v>1</v>"]])) },
      { name: "Pivot", body: sheetData(row(3, [["A3", "<v>1</v>"]]), row(9, [["A9", "<v>2</v>"]])), rels: [{ id: "rIdP", type: "pivotTable", target: "../pivotTables/pivotTable1.xml" }] },
    ],
    bookRels: [{ id: "rIdCache", ...cache }],
    parts: {
      "xl/pivotTables/pivotTable1.xml": { contentType: `${CT}.spreadsheetml.pivotTable+xml`, text: `<pivotTableDefinition xmlns="${NS.sml}" name="P" cacheId="1"><location ref="A3:D7" firstHeaderRow="1" firstDataRow="2" firstDataCol="1"/></pivotTableDefinition>`, rels: [{ id: "rId1", ...cache, target: `../${cache.target}` }] },
      "xl/pivotCache/pivotCacheDefinition1.xml": { contentType: `${CT}.spreadsheetml.pivotCacheDefinition+xml`, text: `<pivotCacheDefinition xmlns="${NS.sml}" xmlns:r="${NS.r}"><cacheSource type="worksheet"><worksheetSource ref="A1:C4" sheet="Data"/></cacheSource></pivotCacheDefinition>` },
    },
  });
  const reads = [area(DATA, 1, 1, 4, 3)];
  expect(kept(m, "/xl/pivotTables/pivotTable1.xml")).toMatchObject({ kind: "pivot_table", sheet: PIVOT, occupies: [area(PIVOT, 3, 1, 7, 4)], reads, shifts: "no" });
  expect(kept(m, "/xl/pivotCache/pivotCacheDefinition1.xml")).toMatchObject({ kind: "pivot_cache", sheet: null, reads });
  expect([m.sheets[1]?.cells.get(3, 1)?.role, m.sheets[1]?.cells.get(9, 1)?.role]).toEqual(["pivot_cell", "own"]);
});

test("a part that ao cannot read may read any cell, and one that names none reads none", () => {
  const m = model({
    sheets: [{ name: "Data", body: sheetData(), rels: [{ id: "rIdS", type: "http://schemas.microsoft.com/office/2007/relationships/slicer", target: "../slicers/slicer1.xml" }, { id: "rIdU", type: "http://example.org/relationships/mystery", target: "../mystery/part1.xml" }, { id: "rIdPr", type: "printerSettings", target: "../printerSettings/printerSettings1.bin" }] }],
    parts: {
      "xl/slicers/slicer1.xml": { contentType: "application/vnd.ms-excel.slicer+xml", text: '<slicers xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"/>' },
      "xl/mystery/part1.xml": { contentType: "application/xml", text: "<m/>" },
      "xl/printerSettings/printerSettings1.bin": { contentType: `${CT}.spreadsheetml.printerSettings`, text: new Uint8Array([1, 2, 3]) },
    },
  });
  const said = [["slicers/slicer1.xml", "slicer", "opaque"], ["mystery/part1.xml", "other", "opaque"], ["printerSettings/printerSettings1.bin", "printer_settings", "complete"]];
  for (const [part, kind, scan] of said) expect(kept(m, `/xl/${part}`)).toMatchObject({ kind, scan, reads: [], occupies: [] });
});

test("a check box that stands in a part for newer programs is read from the first form that is given", () => {
  const box = (at: string): string => `<control shapeId="1025" r:id="rIdC" name="Check Box 1">${at}</control>`;
  const placed = box(`<controlPr defaultSize="0"><anchor moveWithCells="1"><from>${corner("from", 1, 2).slice(10, -11)}</from><to>${corner("to", 3, 4).slice(8, -9)}</to></anchor></controlPr>`);
  const either = (inner: string): string => `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:xdr="${NS.xdr}">${inner}</mc:AlternateContent>`;
  const read = (controls: string): WorkbookModel =>
    model({
      sheets: [{ name: "Data", body: `${sheetData(row(1, [["A1", "<v>1</v>"]]))}${either(controls)}`, rels: [{ id: "rIdC", type: "ctrlProp", target: "../ctrlProps/ctrlProp1.xml" }] }],
      parts: { "xl/ctrlProps/ctrlProp1.xml": { contentType: "application/vnd.ms-excel.controlproperties+xml", text: '<formControlPr xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" objectType="CheckBox" fmlaLink="$E$5"/>' } },
    });
  const nested = `<mc:Choice Requires="x14"><controls><mc:AlternateContent><mc:Choice Requires="x14">${placed}</mc:Choice><mc:Fallback>${box("")}</mc:Fallback></mc:AlternateContent></controls></mc:Choice>`;
  const two = `<mc:Choice Requires="x14"><controls>${placed}</controls></mc:Choice><mc:Choice Requires="x15"><sheetProtection sheet="1"/></mc:Choice>`;
  for (const m of [read(nested), read(`<mc:Fallback><controls>${placed}</controls></mc:Fallback>`), read(two)])
    expect([m.sheets[0]?.protected, m.kept.find((k) => k.kind === "control")?.occupies]).toEqual([false, [area(DATA, 3, 2, 5, 4)]]);
});
