// Word's starter: one empty paragraph and the ten styles a person expects by name, written by the core's own writer
// from code, so no committed file another program saved stands behind a new document. The bytes depend on the page
// size alone: the writer stamps no clock.
import type { NewPage } from "@agentic-office/contracts";
import { XML_DECLARATION } from "../opc/edits.ts";
import { writeZip } from "../opc/zip-write.ts";
import { wholeData } from "../opc/part-data.ts";
import { encodeUtf8 } from "../xml/codec.ts";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG = "http://schemas.openxmlformats.org/package/2006/relationships";
const MAIN = "application/vnd.openxmlformats-officedocument.wordprocessingml";

/** Twentieths of a point: US Letter is 8.5 by 11 inches, A4 210 by 297 mm; one-inch margins on both. */
const PAGES: Readonly<Record<NewPage, { readonly w: number; readonly h: number }>> = {
  letter: { w: 12240, h: 15840 },
  a4: { w: 11906, h: 16838 },
};
const MARGIN = 1440;

const style = (type: string, id: string, name: string, body: string, isDefault = false): string =>
  `<w:style w:type="${type}"${isDefault ? ' w:default="1"' : ""} w:styleId="${id}"><w:name w:val="${name}"/>${body}</w:style>`;
const NEXT = '<w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>';
const heading = (n: 1 | 2 | 3, size: number): string =>
  style(
    "paragraph",
    `Heading${n}`,
    `heading ${n}`,
    `${NEXT}<w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="${n === 1 ? 360 : 240}" w:after="80"/><w:outlineLvl w:val="${n - 1}"/></w:pPr><w:rPr><w:b/><w:bCs/><w:sz w:val="${size}"/><w:szCs w:val="${size}"/></w:rPr>`,
  );
/** A list style's paragraph: its numbering instance, the list's own indent, and no space between items. */
const listStyle = (id: string, name: string, numId: number): string =>
  style(
    "paragraph",
    id,
    name,
    `<w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:numPr><w:numId w:val="${numId}"/></w:numPr><w:ind w:left="360" w:hanging="360"/><w:contextualSpacing/></w:pPr>`,
  );
const BORDER = 'w:val="single" w:sz="4" w:space="0" w:color="auto"';

const STYLES = [
  style("paragraph", "Normal", "Normal", "<w:qFormat/>", true),
  style(
    "paragraph",
    "Title",
    "Title",
    `${NEXT}<w:pPr><w:spacing w:after="80"/><w:contextualSpacing/></w:pPr><w:rPr><w:kern w:val="28"/><w:sz w:val="56"/><w:szCs w:val="56"/></w:rPr>`,
  ),
  style(
    "paragraph",
    "Subtitle",
    "Subtitle",
    `${NEXT}<w:pPr><w:spacing w:after="160"/></w:pPr><w:rPr><w:color w:val="595959"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr>`,
  ),
  heading(1, 32),
  heading(2, 26),
  heading(3, 24),
  listStyle("ListBullet", "List Bullet", 1),
  listStyle("ListNumber", "List Number", 2),
  style(
    "paragraph",
    "Quote",
    "Quote",
    `${NEXT}<w:pPr><w:spacing w:before="200" w:after="160"/><w:ind w:left="864" w:right="864"/></w:pPr><w:rPr><w:i/><w:iCs/><w:color w:val="404040"/></w:rPr>`,
  ),
  // The default table style, so a table doc.insert makes without `like` is drawn with its grid.
  style(
    "table",
    "TableGrid",
    "Table Grid",
    `<w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblBorders><w:top ${BORDER}/><w:left ${BORDER}/><w:bottom ${BORDER}/><w:right ${BORDER}/><w:insideH ${BORDER}/><w:insideV ${BORDER}/></w:tblBorders><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr>`,
    true,
  ),
];

const DEFAULTS =
  '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Calibri" w:cs="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-US" w:eastAsia="en-US" w:bidi="ar-SA"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>';

/** One level, the first, of a single-level list. */
const level = (fmt: string, text: string, pStyle: string): string =>
  `<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:pStyle w:val="${pStyle}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="360" w:hanging="360"/></w:pPr></w:lvl>`;
const NUMBERING = [
  `<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="singleLevel"/>${level("bullet", "•", "ListBullet")}</w:abstractNum>`,
  `<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="singleLevel"/>${level("decimal", "%1.", "ListNumber")}</w:abstractNum>`,
  '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>',
  '<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>',
].join("");

const SETTINGS =
  '<w:defaultTabStop w:val="720"/><w:characterSpacingControl w:val="doNotCompress"/><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>';

const rel = (id: string, type: string, target: string): string =>
  `<Relationship Id="${id}" Type="${R}/${type}" Target="${target}"/>`;
const override = (part: string, type: string): string =>
  `<Override PartName="/${part}" ContentType="${MAIN}.${type}+xml"/>`;

function body(page: NewPage): string {
  const { w, h } = PAGES[page];
  const margins = `w:top="${MARGIN}" w:right="${MARGIN}" w:bottom="${MARGIN}" w:left="${MARGIN}" w:header="720" w:footer="720" w:gutter="0"`;
  return `<w:body><w:p/><w:sectPr><w:pgSz w:w="${w}" w:h="${h}"/><w:pgMar ${margins}/><w:cols w:space="720"/></w:sectPr></w:body>`;
}

/** The parts in archive order, the content types first. */
function parts(page: NewPage): readonly (readonly [string, string])[] {
  return [
    [
      "[Content_Types].xml",
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${override("word/document.xml", "document.main")}${override("word/styles.xml", "styles")}${override("word/numbering.xml", "numbering")}${override("word/settings.xml", "settings")}</Types>`,
    ],
    [
      "_rels/.rels",
      `<Relationships xmlns="${PKG}">${rel("rId1", "officeDocument", "word/document.xml")}</Relationships>`,
    ],
    ["word/document.xml", `<w:document xmlns:w="${W}" xmlns:r="${R}">${body(page)}</w:document>`],
    [
      "word/_rels/document.xml.rels",
      `<Relationships xmlns="${PKG}">${rel("rId1", "styles", "styles.xml")}${rel("rId2", "numbering", "numbering.xml")}${rel("rId3", "settings", "settings.xml")}</Relationships>`,
    ],
    ["word/styles.xml", `<w:styles xmlns:w="${W}">${DEFAULTS}${STYLES.join("")}</w:styles>`],
    ["word/numbering.xml", `<w:numbering xmlns:w="${W}">${NUMBERING}</w:numbering>`],
    ["word/settings.xml", `<w:settings xmlns:w="${W}">${SETTINGS}</w:settings>`],
  ];
}

/** A new Word file: one empty paragraph in Normal, the ten styles, and the page size the policy names. */
export function docxStarter(page: NewPage): Uint8Array {
  const entries = parts(page).map(([name, xml]) => ({
    kind: "data" as const,
    name,
    data: wholeData(encodeUtf8(`${XML_DECLARATION}${xml}`)),
    like: null,
  }));
  return writeZip(entries, new Uint8Array(0), new Uint8Array(0));
}
