// Small workbooks for the tests of read and change: ao's own new-file starter with sheets written by hand as
// SpreadsheetML, and a file's parts read back from its bytes.
import {
  CONTENT_TYPES_PART,
  DEFAULT_LIMITS,
  openPackage,
  packageParts,
  partBytes,
  partXml,
  replaceParts,
  savePackage,
  xlsxStarter,
  XML_DECLARATION,
  type PartEdit,
} from "@agentic-office/service/core";
import type { OpenDocument } from "@agentic-office/contracts";
import { columnLetters, type PartName } from "@agentic-office/types";

const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml";

/** The cell styles by their place: plain, a day, money, bold, one left open for a protected sheet, a day with its time as the system shows it, a day in German, and the system's long date. */
export const DAY = 1, MONEY = 2, BOLD = 3, OPEN = 4, MOMENT = 5, GERMAN = 6, LONG = 7;
const STYLES = `${XML_DECLARATION}<styleSheet ${NS}><numFmts count="4"><numFmt numFmtId="164" formatCode="yyyy\\-mm\\-dd"/><numFmt numFmtId="165" formatCode="#,##0.00"/><numFmt numFmtId="166" formatCode="[$-407]d\\. mmmm\\ yyyy"/><numFmt numFmtId="167" formatCode="[$-F800]dddd\\,\\ mmmm\\ dd\\,\\ yyyy"/></numFmts><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="8"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection locked="0"/></xf>${[22, 166, 167].map((n) => `<xf numFmtId="${n}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`).join("")}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;

/** A typed value; or a formula with what it came to, the cells it fills where it fills several, or a value with its style. */
export type Given = number | string | boolean | null | { readonly f?: string; readonly fills?: string; readonly v?: number | string | boolean; readonly s?: number };
export interface SheetGiven {
  readonly name: string;
  readonly rows: readonly (readonly Given[])[];
  /** Elements of the sheet before its cells, as <cols>, and after them, as <sheetProtection>. */
  readonly before?: string;
  readonly after?: string;
  readonly state?: "hidden";
  /** The height of each row as somebody set it by hand, in points. */
  readonly height?: number;
  /** A pivot table drawn on this sheet, which counts the cells of another; `fields` are their headings. */
  readonly pivot?: { readonly name: string; readonly at: string; readonly sheet: string; readonly counts: string; readonly fields: readonly string[] };
  /** A table over these cells, whose first row is its headings. */
  readonly table?: { readonly name: string; readonly ref: string; readonly columns: readonly string[] };
}

const escaped = (s: string): string => s.replaceAll("&", "&amp;").replaceAll("<", "&lt;");

function cell(given: Given, at: string): string {
  if (given === null) return "";
  const { f, fills, v, s } = typeof given === "object" ? given : { v: given };
  const style = s === undefined ? "" : ` s="${s}"`;
  const formula = f === undefined ? "" : `<f${fills === undefined ? "" : ` t="array" ref="${fills}"`}>${escaped(f)}</f>`;
  if (v === undefined) return `<c r="${at}"${style}>${formula}</c>`;
  if (typeof v === "string" && f === undefined) return `<c r="${at}"${style} t="inlineStr"><is><t xml:space="preserve">${escaped(v)}</t></is></c>`;
  const type = typeof v === "string" ? ' t="str"' : typeof v === "boolean" ? ' t="b"' : "";
  return `<c r="${at}"${style}${type}>${formula}<v>${typeof v === "boolean" ? Number(v) : escaped(String(v))}</v></c>`;
}

function opened(bytes: Uint8Array): OpenDocument {
  const r = openPackage(bytes, DEFAULT_LIMITS, ["spreadsheet"]);
  if (!r.ok) throw new Error(r.refusal.detail);
  return r.doc;
}

/** `names`: the elements of <definedNames>. */
export function book(sheets: readonly SheetGiven[], names = ""): Uint8Array {
  const doc = opened(xlsxStarter());
  const edits: PartEdit[] = [{ part: "/xl/styles.xml" as PartName, text: STYLES }];
  const put = (part: string, text: string): void => void edits.push({ part: part as PartName, text: `${XML_DECLARATION}${text}` });
  const types: string[] = [];
  for (const [k, s] of sheets.entries()) {
    const rows = s.rows.map((r, y) => `<row r="${y + 1}"${s.height === undefined ? "" : ` ht="${s.height}" customHeight="1"`}>${r.map((g, x) => cell(g, `${columnLetters(x + 1)}${y + 1}`)).join("")}</row>`).join("");
    const parts = s.table === undefined ? "" : '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>';
    put(`/xl/worksheets/sheet${k + 1}.xml`, `<worksheet ${NS}>${s.before ?? ""}<sheetData>${rows}</sheetData>${s.after ?? ""}${parts}</worksheet>`);
    types.push(`<Override PartName="/xl/worksheets/sheet${k + 1}.xml" ContentType="${TYPE}.worksheet+xml"/>`);
    if (s.pivot !== undefined) {
      const { name, at, sheet, counts, fields } = s.pivot;
      const [cache, rels] = ["pivotCacheDefinition", 'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"'];
      put(`/xl/pivotCache/${cache}1.xml`, `<${cache} ${NS} refreshedBy="Ann"><cacheSource type="worksheet"><worksheetSource ref="${counts}" sheet="${sheet}"/></cacheSource><cacheFields count="${fields.length}">${fields.map((f) => `<cacheField name="${f}" numFmtId="0"><sharedItems/></cacheField>`).join("")}</cacheFields></${cache}>`);
      put("/xl/pivotTables/pivotTable1.xml", `<pivotTableDefinition ${NS} name="${name}" cacheId="7"><location ref="${at}" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/><pivotFields count="${fields.length}">${fields.map((_, n) => `<pivotField${n === 0 ? ' axis="axisRow"' : n === fields.length - 1 ? ' dataField="1"' : ""} showAll="0"/>`).join("")}</pivotFields></pivotTableDefinition>`);
      put("/xl/pivotTables/_rels/pivotTable1.xml.rels", `<Relationships ${rels}><Relationship Id="rId1" Type="${REL}/${cache}" Target="../pivotCache/${cache}1.xml"/></Relationships>`);
      put(`/xl/worksheets/_rels/sheet${k + 1}.xml.rels`, `<Relationships ${rels}><Relationship Id="rId1" Type="${REL}/pivotTable" Target="../pivotTables/pivotTable1.xml"/></Relationships>`);
      types.push(`<Override PartName="/xl/pivotTables/pivotTable1.xml" ContentType="${TYPE}.pivotTable+xml"/><Override PartName="/xl/pivotCache/${cache}1.xml" ContentType="${TYPE}.${cache}+xml"/>`);
    }
    if (s.table === undefined) continue;
    const { name, ref, columns } = s.table;
    put(`/xl/tables/table${k + 1}.xml`, `<table ${NS} id="${k + 1}" name="${name}" displayName="${name}" ref="${ref}"><autoFilter ref="${ref}"/><tableColumns count="${columns.length}">${columns.map((c, n) => `<tableColumn id="${n + 1}" name="${c}"/>`).join("")}</tableColumns></table>`);
    put(`/xl/worksheets/_rels/sheet${k + 1}.xml.rels`, `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/table" Target="../tables/table${k + 1}.xml"/></Relationships>`);
    types.push(`<Override PartName="/xl/tables/table${k + 1}.xml" ContentType="${TYPE}.table+xml"/>`);
  }
  const pivoted = sheets.some((s) => s.pivot !== undefined);
  const tabs = sheets.map((s, k) => `<sheet name="${escaped(s.name)}" sheetId="${k + 1}"${s.state === undefined ? "" : ` state="${s.state}"`} r:id="rId${k + 1}"/>`).join("");
  put("/xl/workbook.xml", `<workbook ${NS}><sheets>${tabs}</sheets>${names === "" ? "" : `<definedNames>${names}</definedNames>`}${pivoted ? '<pivotCaches><pivotCache cacheId="7" r:id="rId80"/></pivotCaches>' : ""}</workbook>`);
  const own = pivoted ? `<Relationship Id="rId80" Type="${REL}/pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition1.xml"/>` : "";
  const rels = sheets.map((_, k) => `<Relationship Id="rId${k + 1}" Type="${REL}/worksheet" Target="worksheets/sheet${k + 1}.xml"/>`).join("");
  put("/xl/_rels/workbook.xml.rels", `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels}${own}<Relationship Id="rId90" Type="${REL}/styles" Target="styles.xml"/><Relationship Id="rId91" Type="${REL}/sharedStrings" Target="sharedStrings.xml"/></Relationships>`);
  const listed = partXml(doc, CONTENT_TYPES_PART);
  const kept = (listed?.ok === true ? listed.xml.text : "").replace(/<Override [^>]*PartName="\/xl\/worksheets\/[^>]*\/>/gu, "").replace("</Types>", `${types.join("")}</Types>`);
  edits.push({ part: CONTENT_TYPES_PART, text: kept });
  const made = replaceParts(doc, edits);
  if (!made.ok) throw new Error(made.refusal.detail);
  return savePackage(made.doc);
}

/** The workbook with a chart of columns beside the first sheet's list, A2:B4, whose title is the cell `title` names. */
export function withChart(bytes: Uint8Array, title: string): Uint8Array {
  const doc = opened(bytes);
  const sheet = title.split("!")[0] ?? "";
  const [draw, chart] = ["http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing", "http://schemas.openxmlformats.org/drawingml/2006/chart"];
  const cells = (tag: string, kind: "str" | "num", ref: string): string => `<c:${tag}><c:${kind}Ref><c:f>${ref}</c:f></c:${kind}Ref></c:${tag}>`;
  const links = (type: string, to: string): string => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/${type}" Target="${to}"/></Relationships>`;
  const text = (part: string): string => {
    const read = partXml(doc, part as PartName);
    if (read?.ok !== true) throw new Error(part);
    return read.xml.tokens.source;
  };
  const parts: [string, string][] = [
    ["/xl/worksheets/sheet1.xml", text("/xl/worksheets/sheet1.xml").replace("</worksheet>", '<drawing r:id="rId1"/></worksheet>')],
    ["/xl/worksheets/_rels/sheet1.xml.rels", `${XML_DECLARATION}${links("drawing", "../drawings/drawing1.xml")}`],
    ["/xl/drawings/drawing1.xml", `${XML_DECLARATION}<xdr:wsDr xmlns:xdr="${draw}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:twoCellAnchor><xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>12</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${chart}"><c:chart xmlns:c="${chart}" xmlns:r="${REL}" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`],
    ["/xl/drawings/_rels/drawing1.xml.rels", `${XML_DECLARATION}${links("chart", "../charts/chart1.xml")}`],
    ["/xl/charts/chart1.xml", `${XML_DECLARATION}<c:chartSpace xmlns:c="${chart}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:title><c:tx><c:strRef><c:f>${title}</c:f></c:strRef></c:tx></c:title><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:ser><c:idx val="0"/><c:order val="0"/>${cells("cat", "str", `${sheet}!$A$2:$A$4`)}${cells("val", "num", `${sheet}!$B$2:$B$4`)}</c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:scaling/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`],
    [CONTENT_TYPES_PART, text(CONTENT_TYPES_PART).replace("</Types>", '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/><Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>')],
  ];
  const made = replaceParts(doc, parts.map(([part, xml]) => ({ part: part as PartName, text: xml })));
  if (!made.ok) throw new Error(made.refusal.detail);
  return savePackage(made.doc);
}

/** The workbook with what it remembers of another one, which its formulas name as [1]. */
export function withLink(bytes: Uint8Array, link: { readonly file: string; readonly sheets: Readonly<Record<string, Readonly<Record<string, number | string>>>>; readonly names?: Readonly<Record<string, string>> }): Uint8Array {
  const doc = opened(bytes);
  const text = (part: string): string => {
    const read = partXml(doc, part as PartName);
    if (read?.ok !== true) throw new Error(part);
    return read.xml.tokens.source;
  };
  const list = (tag: string, of: readonly string[]): string => (of.length === 0 ? "" : `<${tag}>${of.join("")}</${tag}>`);
  const cells = (all: Readonly<Record<string, number | string>>): string => {
    const rows = Map.groupBy(Object.entries(all), ([at]) => at.replace(/\D/gu, ""));
    return [...rows].map(([r, own]) => `<row r="${r}">${own.map(([at, v]) => `<cell r="${at}"${typeof v === "string" ? ' t="str"' : ""}><v>${v}</v></cell>`).join("")}</row>`).join("");
  };
  const names = Object.entries(link.names ?? {}).map(([n, to]) => `<definedName name="${n}" refersTo="=${to}"/>`);
  const book = `<externalBook r:id="rId1">${list("sheetNames", Object.keys(link.sheets).map((n) => `<sheetName val="${n}"/>`))}${list("definedNames", names)}${list("sheetDataSet", Object.values(link.sheets).map((all, k) => `<sheetData sheetId="${k}">${cells(all)}</sheetData>`))}</externalBook>`;
  const rels = 'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"';
  const parts: [string, string][] = [
    ["/xl/externalLinks/externalLink1.xml", `${XML_DECLARATION}<externalLink ${NS}>${book}</externalLink>`],
    ["/xl/externalLinks/_rels/externalLink1.xml.rels", `${XML_DECLARATION}<Relationships ${rels}><Relationship Id="rId1" Type="${REL}/externalLinkPath" Target="${link.file}" TargetMode="External"/></Relationships>`],
    ["/xl/workbook.xml", text("/xl/workbook.xml").replace("</sheets>", '</sheets><externalReferences><externalReference r:id="rIdL1"/></externalReferences>')],
    ["/xl/_rels/workbook.xml.rels", text("/xl/_rels/workbook.xml.rels").replace("</Relationships>", `<Relationship Id="rIdL1" Type="${REL}/externalLink" Target="externalLinks/externalLink1.xml"/></Relationships>`)],
    [CONTENT_TYPES_PART, text(CONTENT_TYPES_PART).replace("</Types>", `<Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="${TYPE}.externalLink+xml"/></Types>`)],
  ];
  const made = replaceParts(doc, parts.map(([part, xml]) => ({ part: part as PartName, text: xml })));
  if (!made.ok) throw new Error(made.refusal.detail);
  return savePackage(made.doc);
}

/** Each part of a file and its bytes. */
export function partsOf(bytes: Uint8Array): Map<string, string> {
  const doc = opened(bytes);
  return new Map(
    packageParts(doc).map((p) => {
      const read = partBytes(doc, p.name);
      return [String(p.name), read?.ok === true ? Buffer.from(read.bytes).toString("latin1") : ""] as const;
    }),
  );
}
