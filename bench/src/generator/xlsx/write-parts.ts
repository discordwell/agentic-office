// The parts beside the worksheets: tables, notes with their VML, a chart's drawing and chart part, the dynamic-array
// metadata, shared strings and the document properties. Each follows ECMA-376 Part 1 and MS-XLSX 2.3 for
// `xl/metadata.xml`'s dynamic-array type.
import { escAttr, escText } from "../../reference/xml.ts";
import type { XChart, XNote, XPicture, XTable } from "./book.ts";
import { MAIN, REL } from "./write-sheet.ts";

const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";

export function tableXml(decl: string, id: number, t: XTable): string {
  const [first = "", last = ""] = t.ref.split(":");
  const lastRow = Number(/\d+$/.exec(last)?.[0] ?? "0");
  const filter = t.totals ? `${first}:${last.replace(/\d+$/, String(lastRow - 1))}` : t.ref;
  const cols = t.columns.map((c, i) => {
    const label = c.totalsLabel === undefined ? "" : ` totalsRowLabel="${escAttr(c.totalsLabel)}"`;
    const fn = c.totalsFunction === undefined ? "" : ` totalsRowFunction="${c.totalsFunction}"`;
    const calc =
      c.calculated === undefined
        ? ""
        : `<calculatedColumnFormula>${escText(c.calculated)}</calculatedColumnFormula>`;
    const head = `<tableColumn id="${i + 1}" name="${escAttr(c.name)}"${label}${fn}`;
    return calc === "" ? `${head}/>` : `${head}>${calc}</tableColumn>`;
  });
  const totals = t.totals ? ' totalsRowCount="1"' : "";
  return `${decl}<table xmlns="${MAIN}" id="${id}" name="${t.name}" displayName="${t.name}" ref="${t.ref}"${totals}><autoFilter ref="${filter}"/><tableColumns count="${cols.length}">${cols.join("")}</tableColumns><tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>`;
}

export function commentsXml(decl: string, notes: readonly XNote[]): string {
  const authors = [...new Set(notes.map((n) => n.author))];
  const list = notes.map(
    (n) =>
      `<comment ref="${n.ref}" authorId="${authors.indexOf(n.author)}"><text><r><rPr><sz val="9"/><color indexed="81"/><rFont val="Tahoma"/><family val="2"/></rPr><t>${escText(n.text)}</t></r></text></comment>`,
  );
  return `${decl}<comments xmlns="${MAIN}"><authors>${authors.map((a) => `<author>${escText(a)}</author>`).join("")}</authors><commentList>${list.join("")}</commentList></comments>`;
}

/** The legacy drawing that places each note's box; x:Row and x:Column count from 0. */
export function vmlXml(
  notes: readonly XNote[],
  sheetIndex: number,
  at: (ref: string) => readonly [number, number],
): string {
  const shapes = notes.map((n, i) => {
    const [row, col] = at(n.ref);
    const anchor = `${col + 1}, 15, ${Math.max(0, row - 1)}, 10, ${col + 3}, 15, ${row + 3}, 4`;
    return `<v:shape id="_x0000_s${1025 + sheetIndex * 1024 + i}" type="#_x0000_t202" style="position:absolute;margin-left:80pt;margin-top:2pt;width:108pt;height:59.25pt;z-index:${i + 1};visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto"><v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${anchor}</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>${row - 1}</x:Row><x:Column>${col - 1}</x:Column></x:ClientData></v:shape>`;
  });
  return `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${sheetIndex + 1}"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>${shapes.join("")}</xml>`;
}

const corner = (tag: string, [col, row]: readonly [number, number]): string =>
  `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;

export function drawingXml(decl: string, chart: XChart): string {
  return drawingPartXml(decl, chart, []);
}

/** A picture's anchor; its image is the drawing's relationship `rel`. */
function pictureXml(p: XPicture, id: number, rel: string): string {
  return `<xdr:twoCellAnchor editAs="oneCell">${corner("from", p.from)}${corner("to", p.to)}<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${id}" name="${escAttr(p.name)}" descr="${escAttr(p.descr)}"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip xmlns:r="${REL}" r:embed="${rel}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>`;
}

/** A sheet's drawing: its chart, the relationship rId1, then its pictures, rId2 on (rId1 on with no chart). */
export function drawingPartXml(
  decl: string,
  chart: XChart | null,
  pictures: readonly XPicture[],
): string {
  const frame =
    chart === null
      ? ""
      : `<xdr:twoCellAnchor>${corner("from", chart.from)}${corner("to", chart.to)}<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="${escAttr(chart.title)}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${C}"><c:chart xmlns:c="${C}" xmlns:r="${REL}" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`;
  const first = chart === null ? 1 : 2;
  const pics = pictures.map((p, i) => pictureXml(p, 3 + i, `rId${first + i}`));
  return `${decl}<xdr:wsDr xmlns:xdr="${XDR}" xmlns:a="${A}">${frame}${pics.join("")}</xdr:wsDr>`;
}

const pts = (values: readonly (string | number)[]): string =>
  `<c:ptCount val="${values.length}"/>${values.map((v, i) => `<c:pt idx="${i}"><c:v>${escText(String(v))}</c:v></c:pt>`).join("")}`;

export function chartXml(decl: string, chart: XChart): string {
  const series = chart.series.map((s, i) => {
    const cache = chart.cache[i] ?? { cat: [], val: [] };
    const colour = chart.fills?.[i] ?? chart.fill;
    const fill =
      colour === undefined
        ? ""
        : `<c:spPr><a:solidFill><a:srgbClr val="${colour}"/></a:solidFill></c:spPr>`;
    return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:strRef><c:f>${escText(s.name)}</c:f></c:strRef></c:tx>${fill}<c:cat><c:strRef><c:f>${escText(s.cat)}</c:f><c:strCache>${pts(cache.cat)}</c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f>${escText(s.val)}</c:f><c:numCache><c:formatCode>General</c:formatCode>${pts(cache.val)}</c:numCache></c:numRef></c:val></c:ser>`;
  });
  const title = `<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>${escText(chart.title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`;
  const axes = `<c:catAx><c:axId val="10"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="20"/></c:catAx><c:valAx><c:axId val="20"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="10"/></c:valAx>`;
  return `${decl}<c:chartSpace xmlns:c="${C}" xmlns:a="${A}" xmlns:r="${REL}"><c:chart>${title}<c:autoTitleDeleted val="0"/><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${series.join("")}<c:axId val="10"/><c:axId val="20"/></c:barChart>${axes}</c:plotArea><c:plotVisOnly val="1"/></c:chart></c:chartSpace>`;
}

/** One dynamic-array cell metadata record, which every spill anchor's cm="1" names. */
export function metadataXml(decl: string): string {
  return `${decl}<metadata xmlns="${MAIN}" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>`;
}

export function sharedStringsXml(decl: string, uses: number, items: readonly string[]): string {
  return `${decl}<sst xmlns="${MAIN}" count="${uses}" uniqueCount="${items.length}">${items.join("")}</sst>`;
}

/** Fixed dates, so the same seed gives the same bytes. */
export function coreXml(decl: string, title: string): string {
  const when = "2026-01-05T09:00:00Z";
  return `${decl}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>${escText(title)}</dc:title><dc:creator>ao workbook generator</dc:creator><cp:lastModifiedBy>ao workbook generator</cp:lastModifiedBy><dcterms:created xsi:type="dcterms:W3CDTF">${when}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${when}</dcterms:modified></cp:coreProperties>`;
}

export function appXml(decl: string, sheets: readonly string[]): string {
  const titles = sheets.map((s) => `<vt:lpstr>${escText(s)}</vt:lpstr>`).join("");
  return `${decl}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>ao workbook generator</Application><DocSecurity>0</DocSecurity><ScaleCrop>false</ScaleCrop><HeadingPairs><vt:vector size="2" baseType="variant"><vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant><vt:variant><vt:i4>${sheets.length}</vt:i4></vt:variant></vt:vector></HeadingPairs><TitlesOfParts><vt:vector size="${sheets.length}" baseType="lpstr">${titles}</vt:vector></TitlesOfParts><LinksUpToDate>false</LinksUpToDate><SharedDoc>false</SharedDoc><HyperlinksChanged>false</HyperlinksChanged></Properties>`;
}

export const noteCell = (ref: string): readonly [number, number] => {
  const m = /^([A-Z]+)(\d+)$/.exec(ref);
  let col = 0;
  for (const ch of m?.[1] ?? "") col = col * 26 + ch.charCodeAt(0) - 64;
  return [Number(m?.[2] ?? "1"), col];
};
