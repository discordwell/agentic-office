// Workbooks for the part holders' tests, written part by part: "Data", a list with a header row (Item, B, C, D, E),
// labels r2 to r10 in column A and numbers in B to E, and "Other", a second sheet; and whatever a case hangs on Data:
// a drawing with a chart, notes and their VML, threaded comments, an extLst, a pivot table, or a table.
import type { SheetKey } from "@agentic-office/types";
import { book, row, sheetData, type Book } from "../refs.fixture.ts";
import type { BookSpec, PartSpec, RelSpec } from "../../sml/fixtures/book.fixture.ts";

export const DATA = 1 as SheetKey;
export const OTHER = 2 as SheetKey;

export const NS = {
  sml: "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
  xdr: "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
  c: "http://schemas.openxmlformats.org/drawingml/2006/chart",
  x14: "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main",
  xm: "http://schemas.microsoft.com/office/excel/2006/main",
  threaded: "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments",
};
export const CT = "application/vnd.openxmlformats-officedocument";

const text = (ref: string, s: string): readonly [string, string, string] => [
  ref,
  `<is><t>${s}</t></is>`,
  't="inlineStr"',
];

/** Data!A1:E10: a header row, then a label and four numbers on each row. */
export function grid(): string {
  const head = ["Item", "B", "C", "D", "E"].map((h, i) => text(`${"ABCDE"[i] ?? ""}1`, h));
  const rows = Array.from({ length: 9 }, (_, i) => {
    const r = i + 2;
    return row(r, [
      text(`A${r}`, `r${r}`),
      ...["B", "C", "D", "E"].map((c, k): readonly [string, string] => [
        `${c}${r}`,
        `<v>${r * 10 + k}</v>`,
      ]),
    ]);
  });
  return sheetData(row(1, head), ...rows);
}

export interface PartsSpec {
  /** Worksheet children of Data after <sheetData>: a <drawing>, a <legacyDrawing>, an <extLst>. */
  readonly tail?: string;
  /** Data's own cells, in place of the grid. */
  readonly data?: string;
  readonly rels?: readonly RelSpec[];
  readonly parts?: Readonly<Record<string, PartSpec>>;
  /** The body of Other. */
  readonly other?: string;
  readonly otherRels?: readonly RelSpec[];
  readonly names?: string;
  readonly bookRels?: readonly RelSpec[];
}

export function parts(spec: PartsSpec = {}): Book {
  const s: BookSpec = {
    sheets: [
      {
        name: "Data",
        body: `${spec.data ?? grid()}${spec.tail ?? ""}`,
        ...(spec.rels === undefined ? {} : { rels: spec.rels }),
      },
      {
        name: "Other",
        body: spec.other ?? sheetData(row(1, [["A1", "<v>1</v>"]])),
        ...(spec.otherRels === undefined ? {} : { rels: spec.otherRels }),
      },
    ],
    ...(spec.parts === undefined ? {} : { parts: spec.parts }),
    ...(spec.names === undefined ? {} : { names: spec.names }),
    ...(spec.bookRels === undefined ? {} : { bookRels: spec.bookRels }),
  };
  return book(s);
}

/** A two-cell anchor's corners, 0-based as the file holds them, with editAs when given. */
export function anchor(
  c1: number,
  r1: number,
  c2: number,
  r2: number,
  editAs?: "oneCell" | "absolute",
): string {
  const corner = (tag: string, c: number, r: number): string =>
    `<xdr:${tag}><xdr:col>${c}</xdr:col><xdr:colOff>5</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>7</xdr:rowOff></xdr:${tag}>`;
  const as = editAs === undefined ? "" : ` editAs="${editAs}"`;
  return `<xdr:twoCellAnchor${as}>${corner("from", c1, r1)}${corner("to", c2, r2)}<xdr:sp textlink=""><xdr:nvSpPr><xdr:cNvPr id="2" name="Box ${c1}${r1}${editAs ?? ""}"/></xdr:nvSpPr></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>`;
}

/** A drawing on Data holding these anchors, and a chart whose series read these references. */
export function drawing(anchors: string, series: readonly string[] = []): PartsSpec {
  const chart =
    series.length === 0
      ? {}
      : {
          "xl/charts/chart1.xml": {
            contentType: `${CT}.drawingml.chart+xml`,
            text: `<c:chartSpace xmlns:c="${NS.c}"><c:chart><c:plotArea><c:barChart>${series
              .map((f) => `<c:ser><c:val><c:numRef><c:f>${f}</c:f></c:numRef></c:val></c:ser>`)
              .join("")}</c:barChart></c:plotArea></c:chart></c:chartSpace>`,
          },
        };
  return {
    tail: '<drawing r:id="rIdD"/>',
    rels: [{ id: "rIdD", type: "drawing", target: "../drawings/drawing1.xml" }],
    parts: {
      "xl/drawings/drawing1.xml": {
        contentType: `${CT}.drawing+xml`,
        text: `<xdr:wsDr xmlns:xdr="${NS.xdr}">${anchors}</xdr:wsDr>`,
        ...(series.length === 0
          ? {}
          : { rels: [{ id: "rIdC", type: "chart", target: "../charts/chart1.xml" }] }),
      },
      ...chart,
    },
  };
}

/** A note on `ref`, at 0-based row and column, in a comments part and the VML shape that draws it. */
export function note(ref: string, r0: number, c0: number): PartsSpec {
  const shape = `<v:shape id="_x0000_s1025" type="#_x0000_t202"><v:fill/><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:Anchor>${c0 + 1}, 15, ${r0}, 10, ${c0 + 3}, 15, ${r0 + 3}, 4</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>${r0}</x:Row><x:Column>${c0}</x:Column></x:ClientData></v:shape>`;
  return {
    tail: '<legacyDrawing r:id="rIdV"/>',
    rels: [
      { id: "rIdN", type: "comments", target: "../comments1.xml" },
      { id: "rIdV", type: "vmlDrawing", target: "../drawings/vmlDrawing1.vml" },
    ],
    parts: {
      "xl/comments1.xml": {
        contentType: `${CT}.spreadsheetml.comments+xml`,
        text: `<comments xmlns="${NS.sml}"><authors><author>Ann</author></authors><commentList><comment ref="${ref}" authorId="0"><text><t>check this</t></text></comment></commentList></comments>`,
      },
      "xl/drawings/vmlDrawing1.vml": {
        contentType: `${CT}.vmlDrawing`,
        text: `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shapetype id="_x0000_t202" coordsize="21600,21600"/>${shape}</xml>`,
      },
    },
  };
}

/** Data's extLst holding these ext blocks. */
export const extLst = (...exts: readonly string[]): string => `<extLst>${exts.join("")}</extLst>`;

export const X14_CF = (sqref: string, f: string): string =>
  `<ext uri="{78C0D931-6437-407D-A8EE-F0AAD7539E65}" xmlns:x14="${NS.x14}"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="${NS.xm}"><x14:cfRule type="expression" priority="1" id="{00000000-0000-0000-0000-000000000001}"><xm:f>${f}</xm:f><x14:dxf/></x14:cfRule><xm:sqref>${sqref}</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext>`;

export const X14_DV = (sqref: string, f: string): string =>
  `<ext uri="{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF}" xmlns:x14="${NS.x14}"><x14:dataValidations count="1" xmlns:xm="${NS.xm}"><x14:dataValidation type="list" allowBlank="1"><x14:formula1><xm:f>${f}</xm:f></x14:formula1><xm:sqref>${sqref}</xm:sqref></x14:dataValidation></x14:dataValidations></ext>`;

export const SPARKLINE = (sqref: string, f: string): string =>
  `<ext uri="{05C60535-1F16-4FD2-B633-F4F36F0B64E0}" xmlns:x14="${NS.x14}"><x14:sparklineGroups xmlns:xm="${NS.xm}"><x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f>${f}</xm:f><xm:sqref>${sqref}</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext>`;

/** Two part specs as one: tails joined, relationships and parts merged. */
export function both(a: PartsSpec, b: PartsSpec): PartsSpec {
  return {
    ...a,
    ...b,
    tail: `${a.tail ?? ""}${b.tail ?? ""}`,
    rels: [...(a.rels ?? []), ...(b.rels ?? [])],
    parts: { ...a.parts, ...b.parts },
  };
}

/** A pivot table on `host` at `location`, whose cache reads `ref` on `sheet`. */
export function pivot(
  host: "Data" | "Other",
  location: string,
  sheet: string,
  ref: string,
): PartsSpec {
  const rels = [{ id: "rIdP", type: "pivotTable", target: "../pivotTables/pivotTable1.xml" }];
  const cache = "pivotCacheDefinition";
  return {
    ...(host === "Data" ? { rels } : { otherRels: rels }),
    bookRels: [{ id: "rIdCache", type: cache, target: `pivotCache/${cache}1.xml` }],
    parts: {
      "xl/pivotTables/pivotTable1.xml": {
        contentType: `${CT}.spreadsheetml.pivotTable+xml`,
        text: `<pivotTableDefinition xmlns="${NS.sml}" name="P" cacheId="1"><location ref="${location}" firstHeaderRow="1" firstDataRow="2" firstDataCol="1"/></pivotTableDefinition>`,
        rels: [{ id: "rId1", type: cache, target: `../pivotCache/${cache}1.xml` }],
      },
      [`xl/pivotCache/${cache}1.xml`]: {
        contentType: `${CT}.spreadsheetml.${cache}+xml`,
        text: `<${cache} xmlns="${NS.sml}"><cacheSource type="worksheet"><worksheetSource ref="${ref}" sheet="${sheet}"/></cacheSource></${cache}>`,
      },
    },
  };
}

export const AMOUNT = "T[[#This Row],[Qty]]*T[[#This Row],[Price]]";

export interface TableSpec {
  /** Data rows, 2 to 1 + rows. */
  readonly rows?: number;
  readonly totals?: boolean;
  /** Amount's calculatedColumnFormula. */
  readonly calc?: string;
  /** The body of Other. */
  readonly other?: string;
  readonly names?: string;
}

const PRICE = 10;

function tableXml(spec: TableSpec, last: number, bottom: number): string {
  const totals = spec.totals === true;
  const label = totals ? ' totalsRowLabel="Total"' : "";
  const cols = ["Item", "Qty", "Price"]
    .map((c, i) => `<tableColumn id="${i + 1}" name="${c}"${i === 0 ? label : ""}/>`)
    .join("");
  const fn = totals ? ' totalsRowFunction="sum"' : "";
  const amount = `<tableColumn id="4" name="Amount"${fn}><calculatedColumnFormula>${spec.calc ?? AMOUNT}</calculatedColumnFormula></tableColumn>`;
  const filter = `<autoFilter ref="A1:D${last}"><filterColumn colId="2"><customFilters><customFilter operator="greaterThan" val="0"/></customFilters></filterColumn></autoFilter>`;
  const count = totals ? ' totalsRowCount="1"' : "";
  return `<table xmlns="${NS.sml}" id="1" name="T" displayName="T" ref="A1:D${bottom}"${count}>${filter}<tableColumns count="4">${cols}${amount}</tableColumns><tableStyleInfo name="TableStyleMedium2" showRowStripes="1"/></table>`;
}

export const QUERY = "ExternalData_2";
const FIELDS = ["Item", "Qty", "Price"];

/** "Master List": table T over Item, Qty and Price, filled by query table ExternalData_2 in the shape Excel saves it:
 * the table part's relationship reaches the query table, whose name is a hidden defined name over the table's range,
 * written twice as a file Excel saved holds it, with the connection it refreshes from. */
export function queryBook(rows = 5): Book {
  const last = rows + 1;
  const heads = FIELDS.map((h, i) => text(`${"ABC"[i] ?? ""}1`, h));
  const data = Array.from({ length: rows }, (_, i) => {
    const r = i + 2;
    return row(r, [
      text(`A${r}`, `r${r}`),
      [`B${r}`, `<v>${r}</v>`],
      [`C${r}`, `<v>${r * PRICE}</v>`],
    ]);
  });
  const name = `<definedName name="${QUERY}" localSheetId="0" hidden="1">'Master List'!$A$1:$C$${last}</definedName>`;
  const cols = FIELDS.map(
    (c, i) =>
      `<tableColumn id="${i + 1}" uniqueName="${i + 1}" name="${c}" queryTableFieldId="${i + 1}"/>`,
  ).join("");
  const fields = FIELDS.map(
    (c, i) => `<queryTableField id="${i + 1}" name="${c}" tableColumnId="${i + 1}"/>`,
  ).join("");
  return book({
    sheets: [
      {
        name: "Master List",
        body: `${sheetData(row(1, heads), ...data)}<tableParts count="1"><tablePart r:id="rT"/></tableParts>`,
        rels: [{ id: "rT", type: "table", target: "../tables/table1.xml" }],
      },
      { name: "Other", body: sheetData(row(1, [["A1", "<v>1</v>"]])) },
    ],
    names: `${name}${name}`,
    bookRels: [{ id: "rC", type: "connections", target: "connections.xml" }],
    parts: {
      "xl/connections.xml": {
        contentType: `${CT}.spreadsheetml.connections+xml`,
        text: `<connections xmlns="${NS.sml}"><connection id="1" keepAlive="1" name="Query - T" type="5" refreshedVersion="8" background="1" saveData="1"><dbPr connection="Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=T" command="SELECT * FROM [T]"/></connection></connections>`,
      },
      "xl/tables/table1.xml": {
        contentType: `${CT}.spreadsheetml.table+xml`,
        text: `<table xmlns="${NS.sml}" id="1" name="T" displayName="T" ref="A1:C${last}" tableType="queryTable" totalsRowShown="0"><autoFilter ref="A1:C${last}"/><tableColumns count="3">${cols}</tableColumns><tableStyleInfo name="TableStyleMedium2" showRowStripes="1"/></table>`,
        rels: [{ id: "rQ", type: "queryTable", target: "../queryTables/queryTable1.xml" }],
      },
      "xl/queryTables/queryTable1.xml": {
        contentType: `${CT}.spreadsheetml.queryTable+xml`,
        text: `<queryTable xmlns="${NS.sml}" name="${QUERY}" connectionId="1" autoFormatId="16" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="0"><queryTableRefresh nextId="4"><queryTableFields count="3">${fields}</queryTableFields></queryTableRefresh></queryTable>`,
      },
    },
  });
}

/** Data: table T over Item, Qty, Price and Amount, Amount calculated, a filter on Price, a totals row if asked. */
export function tableBook(spec: TableSpec = {}): Book {
  const n = spec.rows ?? 5;
  const last = n + 1;
  const bottom = spec.totals === true ? last + 1 : last;
  const heads = ["Item", "Qty", "Price", "Amount"].map((h, i) => text(`${"ABCD"[i] ?? ""}1`, h));
  const data = Array.from({ length: n }, (_, i) => {
    const r = i + 2;
    return row(r, [
      text(`A${r}`, `r${r}`),
      [`B${r}`, `<v>${r}</v>`],
      [`C${r}`, `<v>${r * PRICE}</v>`],
      [`D${r}`, `<f>${AMOUNT}</f><v>${r * r * PRICE}</v>`],
    ]);
  });
  const totals =
    spec.totals === true
      ? [
          row(bottom, [
            text(`A${bottom}`, "Total"),
            [`D${bottom}`, "<f>SUBTOTAL(109,T[Amount])</f><v>0</v>"],
          ]),
        ]
      : [];
  return book({
    sheets: [
      {
        name: "Data",
        body: `${sheetData(row(1, heads), ...data, ...totals)}<tableParts count="1"><tablePart r:id="rT"/></tableParts>`,
        rels: [{ id: "rT", type: "table", target: "../tables/table1.xml" }],
      },
      { name: "Other", body: spec.other ?? sheetData(row(1, [["A1", "<v>1</v>"]])) },
    ],
    ...(spec.names === undefined ? {} : { names: spec.names }),
    parts: {
      "xl/tables/table1.xml": {
        contentType: `${CT}.spreadsheetml.table+xml`,
        text: tableXml(spec, last, bottom),
      },
    },
  });
}
