import { describe, expect, test } from "vitest";
import type { SheetKey } from "@agentic-office/types";
import { model, row, sheetData, type BookSpec } from "./fixtures/book.fixture.ts";
import type { KeptPart, WorkbookModel } from "./model.ts";

const DATA = 1 as SheetKey;
const PIVOT = 2 as SheetKey;
const XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const SML = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const CT = "application/vnd.openxmlformats-officedocument";

const area = (sheet: SheetKey, top: number, left: number, bottom: number, right: number) => ({
  sheet,
  range: { top, left, bottom, right },
});
const anchor = (c1: number, r1: number, c2: number, r2: number): string =>
  `<xdr:twoCellAnchor><xdr:from><xdr:col>${c1}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>${c2}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r2}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame/><xdr:clientData/></xdr:twoCellAnchor>`;

function chart(...refs: string[]): string {
  const series = refs
    .map((f) => `<c:ser><c:val><c:numRef><c:f>${f}</c:f></c:numRef></c:val></c:ser>`)
    .join("");
  return `<c:chartSpace xmlns:c="${C}"><c:chart><c:plotArea><c:barChart>${series}</c:barChart></c:plotArea></c:chart></c:chartSpace>`;
}

function withDrawing(
  drawing: string,
  chartXml: string | null,
  extra: Partial<BookSpec> = {},
): BookSpec {
  return {
    names: '<definedName name="Prices" localSheetId="0">Data!$C$2:$C$9</definedName>',
    sheets: [
      {
        name: "Data",
        body: `${sheetData(row(1, [["A1", "<v>1</v>"]]))}<drawing r:id="rIdD"/>`,
        rels: [{ id: "rIdD", type: "drawing", target: "../drawings/drawing1.xml" }],
      },
      ...(extra.sheets ?? []),
    ],
    parts: {
      "xl/drawings/drawing1.xml": {
        contentType: `${CT}.drawing+xml`,
        text: `<xdr:wsDr xmlns:xdr="${XDR}">${drawing}</xdr:wsDr>`,
        ...(chartXml === null
          ? {}
          : { rels: [{ id: "rIdC", type: "chart", target: "../charts/chart1.xml" }] }),
      },
      ...(chartXml === null
        ? {}
        : { "xl/charts/chart1.xml": { contentType: `${CT}.drawingml.chart+xml`, text: chartXml } }),
      ...extra.parts,
    },
    ...(extra.bookRels === undefined ? {} : { bookRels: extra.bookRels }),
  };
}

function kept(m: WorkbookModel, part: string): KeptPart {
  const k = m.kept.find((x) => x.part === part);
  if (k === undefined)
    throw new Error(`${part} is not kept: ${m.kept.map((x) => x.part).join(", ")}`);
  return k;
}

describe("drawings: each cell anchor is the cells it covers, 0-based in the file", () => {
  const m = model(
    withDrawing(
      `${anchor(0, 0, 8, 15)}<xdr:oneCellAnchor><xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="1" cy="1"/><xdr:sp textlink="$B$2"/><xdr:clientData/></xdr:oneCellAnchor><xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="1" cy="1"/><xdr:clientData/></xdr:absoluteAnchor>`,
      chart("Data!$A$1:$A$6", "Data!Prices"),
    ),
  );

  test("a two-cell anchor from col 0 row 0 to col 8 row 15 covers A1:I16, a one-cell anchor its cell, a textlink its cell", () => {
    const d = kept(m, "/xl/drawings/drawing1.xml");
    expect(d).toMatchObject({ kind: "drawing", sheet: DATA, scan: "complete", shifts: "yes" });
    expect(d.reads).toEqual([
      area(DATA, 1, 1, 16, 9),
      area(DATA, 3, 4, 3, 4),
      area(DATA, 2, 2, 2, 2),
    ]);
  });

  test("a chart reads its series, a name followed to its cells, and sits on the sheet its drawing does", () => {
    const c = kept(m, "/xl/charts/chart1.xml");
    expect(c).toMatchObject({ kind: "chart", sheet: DATA, scan: "complete", shifts: "yes" });
    expect(c.reads).toEqual([area(DATA, 1, 1, 6, 1), area(DATA, 2, 3, 9, 3)]);
  });

  test("the parts the reader models are not kept", () => {
    expect(m.kept.map((k) => k.part).filter((p) => /workbook|worksheets/u.test(p))).toEqual([]);
  });
});

describe("a chart series on a sheet the workbook lacks", () => {
  test("reads nothing, so the chart is no hindrance to a row or a column", () => {
    const c = kept(
      model(withDrawing(anchor(0, 0, 1, 1), chart("Gone!$A$1:$A$3"))),
      "/xl/charts/chart1.xml",
    );
    expect([c.scan, c.reads]).toEqual(["complete", []]);
  });
});

describe("legacy VML: a note's x:Row and x:Column, its x:Anchor, and a control's linked cell", () => {
  const note =
    '<x:ClientData ObjectType="Note"><x:Anchor>3, 15, 0, 10, 5, 31, 4, 9</x:Anchor><x:Row>1</x:Row><x:Column>2</x:Column></x:ClientData>';
  const box =
    '<x:ClientData ObjectType="Checkbox"><x:Anchor>1, 0, 6, 0, 2, 0, 7, 0</x:Anchor><x:FmlaLink>$E$5</x:FmlaLink></x:ClientData>';
  const vml = (body: string): BookSpec => ({
    sheets: [
      {
        name: "Data",
        body: `${sheetData()}<legacyDrawing r:id="rIdV"/>`,
        rels: [{ id: "rIdV", type: "vmlDrawing", target: "../drawings/vmlDrawing1.vml" }],
      },
    ],
    parts: {
      "xl/drawings/vmlDrawing1.vml": {
        contentType: `${CT}.vmlDrawing`,
        text: `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shape>${body}<br></v:shape></xml>`,
      },
    },
  });

  test("a note reads C2 and its box D1:F5, and the notes holder shifts it", () => {
    const v = kept(model(vml(note)), "/xl/drawings/vmlDrawing1.vml");
    expect(v).toMatchObject({ kind: "vml", sheet: DATA, scan: "complete", shifts: "yes" });
    expect(v.reads).toEqual([area(DATA, 2, 3, 2, 3), area(DATA, 1, 4, 5, 6)]);
  });

  test("a check box linked to E5 reads E5, and no holder shifts a control's link", () => {
    const v = kept(model(vml(box)), "/xl/drawings/vmlDrawing1.vml");
    expect(v.shifts).toBe("no");
    expect(v.reads).toContainEqual(area(DATA, 5, 5, 5, 5));
  });
});

describe("pivot tables: the location they occupy and the source their cache reads", () => {
  const spec: BookSpec = {
    sheets: [
      { name: "Data", body: sheetData(row(1, [["A1", "<v>1</v>"]])) },
      {
        name: "Pivot",
        body: sheetData(row(3, [["A3", "<v>1</v>"]]), row(9, [["A9", "<v>2</v>"]])),
        rels: [{ id: "rIdP", type: "pivotTable", target: "../pivotTables/pivotTable1.xml" }],
      },
    ],
    bookRels: [
      {
        id: "rIdCache",
        type: "pivotCacheDefinition",
        target: "pivotCache/pivotCacheDefinition1.xml",
      },
    ],
    parts: {
      "xl/pivotTables/pivotTable1.xml": {
        contentType: `${CT}.spreadsheetml.pivotTable+xml`,
        text: `<pivotTableDefinition xmlns="${SML}" name="P" cacheId="1"><location ref="A3:D7" firstHeaderRow="1" firstDataRow="2" firstDataCol="1"/></pivotTableDefinition>`,
        rels: [
          {
            id: "rId1",
            type: "pivotCacheDefinition",
            target: "../pivotCache/pivotCacheDefinition1.xml",
          },
        ],
      },
      "xl/pivotCache/pivotCacheDefinition1.xml": {
        contentType: `${CT}.spreadsheetml.pivotCacheDefinition+xml`,
        text: `<pivotCacheDefinition xmlns="${SML}" xmlns:r="${R}"><cacheSource type="worksheet"><worksheetSource ref="A1:C4" sheet="Data"/></cacheSource></pivotCacheDefinition>`,
      },
    },
  };
  const m = model(spec);

  test("ExcelPivotTableSample's shape: on Pivot at A3:D7, reading Data!A1:C4, refused rather than shifted", () => {
    expect(kept(m, "/xl/pivotTables/pivotTable1.xml")).toMatchObject({
      kind: "pivot_table",
      sheet: PIVOT,
      occupies: [area(PIVOT, 3, 1, 7, 4)],
      reads: [area(DATA, 1, 1, 4, 3)],
      scan: "complete",
      shifts: "no",
    });
  });

  test("the cache is reached from the workbook, so no sheet hosts it", () => {
    expect(kept(m, "/xl/pivotCache/pivotCacheDefinition1.xml")).toMatchObject({
      kind: "pivot_cache",
      sheet: null,
      reads: [area(DATA, 1, 1, 4, 3)],
    });
  });

  test("cells inside the location are pivot cells, cells outside it are not", () => {
    const pivot = m.sheets[1];
    expect([pivot?.cells.get(3, 1)?.role, pivot?.cells.get(9, 1)?.role]).toEqual([
      "pivot_cell",
      "own",
    ]);
  });
});

describe("parts the scanner cannot read are opaque; parts that hold no reference are complete", () => {
  const m = model({
    sheets: [
      {
        name: "Data",
        body: sheetData(),
        rels: [
          {
            id: "rIdS",
            type: "http://schemas.microsoft.com/office/2007/relationships/slicer",
            target: "../slicers/slicer1.xml",
          },
          {
            id: "rIdU",
            type: "http://example.org/relationships/mystery",
            target: "../mystery/part1.xml",
          },
          {
            id: "rIdPr",
            type: "printerSettings",
            target: "../printerSettings/printerSettings1.bin",
          },
        ],
      },
    ],
    bookRels: [{ id: "rIdT", type: "theme", target: "theme/theme1.xml" }],
    parts: {
      "xl/slicers/slicer1.xml": {
        contentType: "application/vnd.ms-excel.slicer+xml",
        text: `<slicers xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"/>`,
      },
      "xl/mystery/part1.xml": { contentType: "application/xml", text: "<m/>" },
      "xl/printerSettings/printerSettings1.bin": {
        contentType: `${CT}.spreadsheetml.printerSettings`,
        text: new Uint8Array([1, 2, 3]),
      },
      "xl/theme/theme1.xml": {
        contentType: `${CT}.theme+xml`,
        text: '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>',
      },
    },
  });

  test.each([
    ["/xl/slicers/slicer1.xml", "slicer", "opaque"],
    ["/xl/mystery/part1.xml", "other", "opaque"],
    ["/xl/printerSettings/printerSettings1.bin", "printer_settings", "complete"],
    ["/xl/theme/theme1.xml", "theme", "complete"],
  ])("%s is %s and %s", (part, kind, scan) => {
    expect(kept(m, part)).toMatchObject({ kind, scan, reads: [], occupies: [] });
  });
});
