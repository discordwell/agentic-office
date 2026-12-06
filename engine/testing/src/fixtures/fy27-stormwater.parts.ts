// No theme, no document properties and no calculation chain, so a receipt counts exactly the parts written here.
import { esc, MAIN_NS, type Strings } from "./fy27-stormwater.sheets.ts";

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT = "application/vnd.openxmlformats-officedocument";

const rels = (list: readonly (readonly [string, string, string])[]): string =>
  `${XML}<Relationships xmlns="${PKG}">${list
    .map(
      ([id, type, target]) => `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"/>`,
    )
    .join("")}</Relationships>`;

export const CONTENT_TYPES: string = `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="vml" ContentType="${CT}.vmlDrawing"/><Override PartName="/xl/workbook.xml" ContentType="${CT}.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${CT}.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="${CT}.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="${CT}.spreadsheetml.styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="${CT}.spreadsheetml.sharedStrings+xml"/><Override PartName="/xl/comments1.xml" ContentType="${CT}.spreadsheetml.comments+xml"/><Override PartName="/xl/drawings/drawing1.xml" ContentType="${CT}.drawing+xml"/><Override PartName="/xl/charts/chart1.xml" ContentType="${CT}.drawingml.chart+xml"/></Types>`;
export const ROOT_RELS: string = rels([["rId1", "officeDocument", "xl/workbook.xml"]]);
export const WORKBOOK: string = `${XML}<workbook ${MAIN_NS}><workbookPr/><bookViews><workbookView activeTab="0"/></bookViews><sheets><sheet name="Lines" sheetId="1" r:id="rId1"/><sheet name="Rates" sheetId="2" r:id="rId2"/></sheets><definedNames><definedName name="BaseFee">Rates!$C$4</definedName><definedName name="FundList">Rates!$A$7:$A$10</definedName></definedNames><calcPr/></workbook>`;
export const WORKBOOK_RELS: string = rels([
  ["rId1", "worksheet", "worksheets/sheet1.xml"],
  ["rId2", "worksheet", "worksheets/sheet2.xml"],
  ["rId3", "styles", "styles.xml"],
  ["rId4", "sharedStrings", "sharedStrings.xml"],
]);
export const LINES_RELS: string = rels([
  ["rId1", "vmlDrawing", "../drawings/vmlDrawing1.vml"],
  ["rId2", "comments", "../comments1.xml"],
]);
export const RATES_RELS: string = rels([["rId1", "drawing", "../drawings/drawing1.xml"]]);
export const DRAWING_RELS: string = rels([["rId1", "chart", "../charts/chart1.xml"]]);

const BLUE = '<color rgb="FF0000FF"/>';
const font = (inner: string): string =>
  `<font>${inner}<sz val="11"/><name val="Calibri"/><family val="2"/></font>`;
/** cellStyleXfs and cellXfs in XF's order; each cellXfs entry names the cell style of the same index. */
const XFS: readonly (readonly [
  name: string,
  numFmt: number,
  font: number,
  fill: number,
  border: number,
])[] = [
  ["Normal", 0, 0, 0, 0],
  ["text", 0, 0, 0, 0],
  ["header", 0, 1, 2, 0],
  ["money input", 164, 2, 0, 0],
  ["money", 165, 0, 0, 0],
  ["percent", 166, 0, 0, 0],
  ["total", 165, 1, 0, 1],
  ["rate input", 167, 2, 0, 0],
  ["percent input", 9, 2, 0, 0],
];
const xf = (
  [, numFmt, fontId, fill, border]: (typeof XFS)[number],
  xfId: number | null,
): string => {
  const applies = `${numFmt === 0 ? "" : ' applyNumberFormat="1"'}${fontId === 0 ? "" : ' applyFont="1"'}${fill === 0 ? "" : ' applyFill="1"'}${border === 0 ? "" : ' applyBorder="1"'}`;
  return `<xf numFmtId="${numFmt}" fontId="${fontId}" fillId="${fill}" borderId="${border}"${xfId === null ? "" : ` xfId="${xfId}"`}${applies}/>`;
};
export const STYLES: string = [
  `${XML}<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">`,
  `<numFmts count="4"><numFmt numFmtId="164" formatCode="${esc("$#,##0")}"/><numFmt numFmtId="165" formatCode="${esc("$#,##0;($#,##0)")}"/><numFmt numFmtId="166" formatCode="0.0%"/><numFmt numFmtId="167" formatCode="${esc("$0.00")}"/></numFmts>`,
  `<fonts count="3">${font("")}${font("<b/>")}${font(BLUE)}</fonts>`,
  '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFD9E1F2"/><bgColor indexed="64"/></patternFill></fill></fills>',
  '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left/><right/><top style="thin"><color auto="1"/></top><bottom/><diagonal/></border></borders>',
  `<cellStyleXfs count="${XFS.length}">${XFS.map((x) => xf(x, null)).join("")}</cellStyleXfs>`,
  `<cellXfs count="${XFS.length}">${XFS.map((x, i) => xf(x, i)).join("")}</cellXfs>`,
  `<cellStyles count="${XFS.length}">${XFS.map(([name], i) => `<cellStyle name="${name}" xfId="${i}"${i === 0 ? ' builtinId="0"' : ""}/>`).join("")}</cellStyles>`,
  '<dxfs count="1"><dxf><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs>',
  "</styleSheet>",
].join("");

export function sharedStrings(sst: Strings): string {
  const items = sst.list.map((s) => `<si><t>${esc(s)}</t></si>`).join("");
  return `${XML}<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${sst.uses}" uniqueCount="${sst.list.length}">${items}</sst>`;
}

export const NOTE = {
  at: "B140",
  author: "Finance",
  text: "Check against the renewal quote before council.",
} as const;
export const COMMENTS: string = `${XML}<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>${NOTE.author}</author></authors><commentList><comment ref="${NOTE.at}" authorId="0"><text><r><t>${esc(NOTE.text)}</t></r></text></comment></commentList></comments>`;
/** Row and Column are zero-based: B140 is row 139, column 1. */
export const VML: string = `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype><v:shape id="_x0000_s1025" type="#_x0000_t202" style="position:absolute;margin-left:200pt;margin-top:2070pt;width:108pt;height:59.25pt;z-index:1;visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto"><v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>2, 15, 138, 10, 4, 15, 142, 4</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>139</x:Row><x:Column>1</x:Column></x:ClientData></v:shape></xml>`;

export const DRAWING: string = `${XML}<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:twoCellAnchor><xdr:from><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>11</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>16</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Fund shares"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="${REL}" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`;

const pt = (i: number, v: string): string => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`;
export function chart(funds: readonly (readonly [string, number])[]): string {
  const cats = funds.map(([f], i) => pt(i, f)).join("");
  const vals = funds.map(([, s], i) => pt(i, String(s))).join("");
  return `${XML}<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${REL}"><c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>Fund shares</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/><c:plotArea><c:layout/><c:pieChart><c:varyColors val="1"/><c:ser><c:idx val="0"/><c:order val="0"/><c:cat><c:strRef><c:f>Rates!$A$7:$A$10</c:f><c:strCache><c:ptCount val="${funds.length}"/>${cats}</c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f>Rates!$B$7:$B$10</c:f><c:numCache><c:formatCode>0%</c:formatCode><c:ptCount val="${funds.length}"/>${vals}</c:numCache></c:numRef></c:val></c:ser><c:firstSliceAng val="0"/></c:pieChart></c:plotArea><c:plotVisOnly val="1"/></c:chart></c:chartSpace>`;
}
