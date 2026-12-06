// The built-in styles a format may add when the document does not define them, as Word adds a built-in style a
// person applies. Each is the few properties Word's default gives it, as the standard's default style sheet and
// LibreOffice's templates show them: not copied from any of Word's own files, and not checked against Word. Written
// with the w prefix; define.ts writes them under the part's own.
import { displayName, type StyleDef, type StyleSheet } from "./styles.ts";

export interface BuiltinStyle {
  readonly id: string;
  /** As Word stores it: built-in names are lower case where Word writes them so. */
  readonly name: string;
  readonly type: "paragraph" | "character" | "table";
  readonly uiPriority: number;
  readonly pPr: string;
  readonly rPr: string;
  /** A paragraph style whose w:next is the default paragraph style. */
  readonly next: boolean;
  /** A table style's own table properties. */
  readonly tblPr?: string;
  /** Other names a person calls it by: Word's interface calls "Normal Table" "Table Normal". */
  readonly aliases?: readonly string[];
}

const MAJOR =
  '<w:rFonts w:asciiTheme="majorHAnsi" w:eastAsiaTheme="majorEastAsia" w:hAnsiTheme="majorHAnsi" w:cstheme="majorBidi"/>';
const color = (hex: string, theme: string, shade: string): string =>
  `<w:color w:val="${hex}" w:themeColor="${theme}" ${shade}/>`;
const ACCENT = color("2F5496", "accent1", 'w:themeShade="BF"');
const DARK = color("1F3763", "accent1", 'w:themeShade="7F"');
const GREY = color("272727", "text1", 'w:themeTint="D8"');
const size = (half: number): string => `<w:sz w:val="${half}"/><w:szCs w:val="${half}"/>`;
const ITALIC = "<w:i/><w:iCs/>";

/** Heading n: kept with the next paragraph, an outline level, the theme's heading font. */
function heading(level: number, before: number, rPr: string): BuiltinStyle {
  return {
    id: `Heading${level}`,
    name: `heading ${level}`,
    type: "paragraph",
    uiPriority: 9,
    pPr: `<w:keepNext/><w:keepLines/><w:spacing w:before="${before}" w:after="0"/><w:outlineLvl w:val="${level - 1}"/>`,
    rPr: `${MAJOR}${rPr}`,
    next: true,
  };
}

const paragraph = (
  id: string,
  name: string,
  uiPriority: number,
  pPr: string,
  rPr: string,
  next = true,
): BuiltinStyle => ({ id, name, type: "paragraph", uiPriority, pPr, rPr, next });
const character = (id: string, name: string, uiPriority: number, rPr: string): BuiltinStyle => ({
  id,
  name,
  type: "character",
  uiPriority,
  pPr: "",
  rPr,
  next: false,
});

const QUOTE_INDENT = '<w:ind w:left="864" w:right="864"/><w:jc w:val="center"/>';
const rule = (side: string): string =>
  `<w:${side} w:val="single" w:sz="4" w:space="10" w:color="4472C4" w:themeColor="accent1"/>`;

const edge = (side: string): string =>
  `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`;
const GRID = ["top", "left", "bottom", "right", "insideH", "insideV"].map(edge).join("");
/** Word's two table styles a person names: its plain grid, and the default every table is based on. */
const TABLES: readonly BuiltinStyle[] = [
  {
    id: "TableGrid",
    name: "Table Grid",
    type: "table",
    uiPriority: 39,
    pPr: '<w:spacing w:after="0" w:line="240" w:lineRule="auto"/>',
    rPr: "",
    next: false,
    tblPr: `<w:tblBorders>${GRID}</w:tblBorders>`,
  },
  {
    id: "TableNormal",
    name: "Normal Table",
    type: "table",
    uiPriority: 99,
    pPr: "",
    rPr: "",
    next: false,
    tblPr:
      '<w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/>' +
      '<w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar>',
    aliases: ["Table Normal"],
  },
];

export const BUILTIN_STYLES: readonly BuiltinStyle[] = [
  heading(1, 240, `${ACCENT}${size(32)}`),
  heading(2, 40, `${ACCENT}${size(26)}`),
  heading(3, 40, `${DARK}${size(24)}`),
  heading(4, 40, `${ITALIC}${ACCENT}`),
  heading(5, 40, ACCENT),
  heading(6, 40, DARK),
  heading(7, 40, `${ITALIC}${DARK}`),
  heading(8, 40, `${GREY}${size(21)}`),
  heading(9, 40, `${ITALIC}${GREY}${size(21)}`),
  paragraph(
    "Title",
    "Title",
    10,
    '<w:spacing w:after="0" w:line="240" w:lineRule="auto"/><w:contextualSpacing/>',
    `${MAJOR}<w:spacing w:val="-10"/><w:kern w:val="28"/>${size(56)}`,
  ),
  paragraph(
    "Subtitle",
    "Subtitle",
    11,
    '<w:spacing w:after="160"/>',
    `${color("5A5A5A", "text1", 'w:themeTint="A5"')}<w:spacing w:val="15"/>`,
  ),
  paragraph(
    "Quote",
    "Quote",
    29,
    `<w:spacing w:before="200" w:after="160"/>${QUOTE_INDENT}`,
    `${ITALIC}${color("404040", "text1", 'w:themeTint="BF"')}`,
  ),
  paragraph(
    "IntenseQuote",
    "Intense Quote",
    30,
    `<w:pBdr>${rule("top")}${rule("bottom")}</w:pBdr>` +
      `<w:spacing w:before="360" w:after="360"/>${QUOTE_INDENT}`,
    `${ITALIC}<w:color w:val="4472C4" w:themeColor="accent1"/>`,
  ),
  // A model reaches for these by name.
  paragraph("BodyText", "Body Text", 99, '<w:spacing w:after="120"/>', "", false),
  paragraph(
    "NoSpacing",
    "No Spacing",
    1,
    '<w:spacing w:after="0" w:line="240" w:lineRule="auto"/>',
    "",
    false,
  ),
  paragraph(
    "ListParagraph",
    "List Paragraph",
    34,
    '<w:ind w:left="720"/><w:contextualSpacing/>',
    "",
    false,
  ),
  // A comment's text and its reference mark, which Word writes in these styles.
  paragraph("CommentText", "annotation text", 99, "", size(20), false),
  character("CommentReference", "annotation reference", 99, size(16)),
  character("Strong", "Strong", 22, "<w:b/><w:bCs/>"),
  character("Emphasis", "Emphasis", 20, ITALIC),
  character(
    "SubtleEmphasis",
    "Subtle Emphasis",
    19,
    `${ITALIC}${color("404040", "text1", 'w:themeTint="BF"')}`,
  ),
  character(
    "IntenseEmphasis",
    "Intense Emphasis",
    21,
    `${ITALIC}<w:color w:val="4472C4" w:themeColor="accent1"/>`,
  ),
  ...TABLES,
];

const key = (name: string): string =>
  name
    .trim()
    .replace(/^\[(.*)\]$/u, "$1")
    .trim()
    .toLowerCase();

/** The built-in style of `type` that `name` names, by its name, an alias or its id; null for none. */
export function builtinNamed(name: string, type: BuiltinStyle["type"]): BuiltinStyle | null {
  const want = key(name);
  const names = (s: BuiltinStyle): string[] => [s.name, s.id, ...(s.aliases ?? [])].map(key);
  return BUILTIN_STYLES.find((s) => s.type === type && names(s).includes(want)) ?? null;
}

/**
 * The built-in style of `type` that `name` names when the document defines no style with that id; null otherwise,
 * and the format refuses the name with style_not_found.
 */
export function builtinStyle(
  sheet: StyleSheet,
  name: string,
  type: BuiltinStyle["type"],
): BuiltinStyle | null {
  const hit = builtinNamed(name, type);
  return hit === null || sheet.byId.has(hit.id) ? null : hit;
}

/** The name a read shows for a built-in style once the document defines it. */
export function builtinShown(sheet: StyleSheet, s: BuiltinStyle): string {
  const def: StyleDef = {
    id: s.id,
    type: s.type,
    name: s.name,
    basedOn: null,
    next: null,
    rPr: {},
    outlineLvl: null,
    numPr: null,
    conditional: new Map(),
    para: {},
    borders: {},
  };
  return displayName({ ...sheet, byId: new Map([[s.id, def]]) }, s.id, s.id);
}

/**
 * The style's w:style element, under the w prefix: a paragraph style based on and followed by the default paragraph
 * style, a table style based on the default table style; Normal Table the default when the document has none.
 */
export function builtinXml(sheet: StyleSheet, s: BuiltinStyle): string {
  const normal = s.type === "table" ? sheet.defaultTable : sheet.defaultParagraph;
  const val = (local: string, v: string): string => `<w:${local} w:val="${v}"/>`;
  const table = s.type === "table";
  const basedOn =
    s.type !== "character" && normal !== null && normal !== s.id ? val("basedOn", normal) : "";
  const next = s.next && normal !== null ? val("next", normal) : "";
  const fallback = table && s.id === "TableNormal" && normal === null ? ' w:default="1"' : "";
  // Word lists Table Grid in its gallery and hides Normal Table until used; a paragraph style is in the style gallery.
  const shown = !table
    ? "<w:qFormat/>"
    : s.uiPriority === 99
      ? "<w:semiHidden/><w:unhideWhenUsed/>"
      : "";
  const tblPr = s.tblPr === undefined ? "" : `<w:tblPr>${s.tblPr}</w:tblPr>`;
  return (
    `<w:style w:type="${s.type}"${fallback} w:styleId="${s.id}">${val("name", s.name)}${basedOn}${next}` +
    `${val("uiPriority", String(s.uiPriority))}${shown}` +
    `${s.pPr === "" ? "" : `<w:pPr>${s.pPr}</w:pPr>`}${s.rPr === "" ? "" : `<w:rPr>${s.rPr}</w:rPr>`}${tblPr}</w:style>`
  );
}
