// A workbook's starter: one empty sheet named Sheet1 and the styles a new workbook starts from, written by the core's
// own writer from code. The one cell format is General, so every number format a cell can name until a write adds one
// is built in. An empty shared-string table makes new text shared, as Excel writes it. The default Office theme, so a
// chart's and a table style's theme colours resolve in every viewer. No document properties and no clock: the bytes are
// always the same.
import { XML_DECLARATION } from "../opc/edits.ts";
import { writeZip } from "../opc/zip-write.ts";
import { wholeData } from "../opc/part-data.ts";
import { encodeUtf8 } from "../xml/codec.ts";
import { OFFICE_THEME, themeXml } from "./theme.ts";

/** The starter's one sheet. */
export const STARTER_SHEET = "Sheet1";

const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG = "http://schemas.openxmlformats.org/package/2006/relationships";
const SML = "application/vnd.openxmlformats-officedocument.spreadsheetml";

const rel = (id: string, type: string, target: string): string =>
  `<Relationship Id="${id}" Type="${R}/${type}" Target="${target}"/>`;
const override = (part: string, type: string): string =>
  `<Override PartName="/${part}" ContentType="${SML}.${type}+xml"/>`;

/**
 * The lists of a new workbook's styles, in the order the format has them. Excel requires the first two fills to be none
 * and gray125, whatever a cell uses.
 */
export const STYLE_LISTS: readonly string[] = [
  '<fonts count="1"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts>',
  '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>',
  '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>',
  '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>',
  '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>',
  '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>',
  '<dxfs count="0"/>',
  '<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>',
];

const SHEET = [
  '<dimension ref="A1"/>',
  '<sheetViews><sheetView tabSelected="1" workbookViewId="0"/></sheetViews>',
  '<sheetFormatPr defaultRowHeight="15"/>',
  "<sheetData/>",
  '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>',
].join("");

/** The parts in archive order, the content types first. */
const PARTS: readonly (readonly [string, string])[] = [
  [
    "[Content_Types].xml",
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${override("xl/workbook.xml", "sheet.main")}${override("xl/worksheets/sheet1.xml", "worksheet")}${override("xl/styles.xml", "styles")}${override("xl/sharedStrings.xml", "sharedStrings")}<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>`,
  ],
  [
    "_rels/.rels",
    `<Relationships xmlns="${PKG}">${rel("rId1", "officeDocument", "xl/workbook.xml")}</Relationships>`,
  ],
  [
    "xl/workbook.xml",
    `<workbook xmlns="${MAIN}" xmlns:r="${R}"><workbookPr/><bookViews><workbookView activeTab="0"/></bookViews><sheets><sheet name="${STARTER_SHEET}" sheetId="1" r:id="rId1"/></sheets><calcPr calcId="191029"/></workbook>`,
  ],
  [
    "xl/_rels/workbook.xml.rels",
    `<Relationships xmlns="${PKG}">${rel("rId1", "worksheet", "worksheets/sheet1.xml")}${rel("rId2", "styles", "styles.xml")}${rel("rId3", "sharedStrings", "sharedStrings.xml")}${rel("rId4", "theme", "theme/theme1.xml")}</Relationships>`,
  ],
  ["xl/worksheets/sheet1.xml", `<worksheet xmlns="${MAIN}" xmlns:r="${R}">${SHEET}</worksheet>`],
  ["xl/styles.xml", `<styleSheet xmlns="${MAIN}">${STYLE_LISTS.join("")}</styleSheet>`],
  ["xl/sharedStrings.xml", `<sst xmlns="${MAIN}" count="0" uniqueCount="0"/>`],
  ["xl/theme/theme1.xml", themeXml(OFFICE_THEME, OFFICE_THEME.name)],
];

/** A new workbook: Sheet1 with no cells, one cell format (General), an empty shared-string table and the Office theme. */
export function xlsxStarter(): Uint8Array {
  const entries = PARTS.map(([name, xml]) => ({
    kind: "data" as const,
    name,
    data: wholeData(encodeUtf8(`${XML_DECLARATION}${xml}`)),
    like: null,
  }));
  return writeZip(entries, new Uint8Array(0), new Uint8Array(0));
}
