// The built-in styles a format may add when the document does not define them, as Word adds a built-in style a
// person applies. Where the file has the style's family, it follows the file's own: a heading level the file's other
// heading levels, Subtitle the file's Title (familyLook). Else each keeps what sets it apart in Word's default (size,
// weight, slant, indents, rules and keeps), as the standard's default style sheet and LibreOffice's templates show
// them, but no font, colour or letter spacing of its own: it takes the document's body font and text colour, so it
// reads as part of the document. Where Word's default is told apart by colour alone, bold stands in. A heading given to
// a line set apart by hand takes that line's colour and weight instead (ops/first-look.ts). Not copied from any of
// Word's own files. Written with the w prefix; define.ts writes them under the part's own.
import {
  FONT_SLOTS,
  mergeProps,
  NO_PROPS,
  THEME_ATTRS,
  type RunProps,
  type ThemeLink,
} from "./props.ts";
import {
  displayName,
  styleChain,
  styleParaProps,
  type StyleDef,
  type StyleSheet,
} from "./styles.ts";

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
  /**
   * Out of the style gallery until used: true, semiHidden and unhideWhenUsed, as Word writes its note styles; "used",
   * unhideWhenUsed alone, as it writes Hyperlink.
   */
  readonly hidden?: true | "used";
}

const size = (half: number): string => `<w:sz w:val="${half}"/><w:szCs w:val="${half}"/>`;
const BOLD = "<w:b/><w:bCs/>";
const ITALIC = "<w:i/><w:iCs/>";

/** Heading n: bold, kept with the next paragraph, an outline level. */
function heading(level: number, before: number, rPr = ""): BuiltinStyle {
  return {
    id: `Heading${level}`,
    name: `heading ${level}`,
    type: "paragraph",
    uiPriority: 9,
    pPr: `<w:keepNext/><w:keepLines/><w:spacing w:before="${before}" w:after="0"/><w:outlineLvl w:val="${level - 1}"/>`,
    rPr: `${BOLD}${rPr}`,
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
const SINGLE = '<w:spacing w:after="0" w:line="240" w:lineRule="auto"/>';
const LINK_COLOR = '<w:color w:val="0563C1" w:themeColor="hyperlink"/>';
const SUPERSCRIPT = '<w:vertAlign w:val="superscript"/>';
const rule = (side: string): string =>
  `<w:${side} w:val="single" w:sz="4" w:space="10" w:color="auto"/>`;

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
  heading(1, 240, size(32)),
  heading(2, 40, size(26)),
  heading(3, 40, size(24)),
  heading(4, 40, ITALIC),
  heading(5, 40),
  heading(6, 40),
  heading(7, 40, ITALIC),
  heading(8, 40, size(21)),
  heading(9, 40, `${ITALIC}${size(21)}`),
  paragraph(
    "Title",
    "Title",
    10,
    '<w:spacing w:after="0" w:line="240" w:lineRule="auto"/><w:contextualSpacing/>',
    `<w:kern w:val="28"/>${size(56)}`,
  ),
  // Word's is grey and letter spaced; plain italic stays with the body it heads.
  paragraph("Subtitle", "Subtitle", 11, '<w:spacing w:after="160"/>', ITALIC),
  paragraph(
    "Quote",
    "Quote",
    29,
    `<w:spacing w:before="200" w:after="160"/>${QUOTE_INDENT}`,
    ITALIC,
  ),
  paragraph(
    "IntenseQuote",
    "Intense Quote",
    30,
    `<w:pBdr>${rule("top")}${rule("bottom")}</w:pBdr>` +
      `<w:spacing w:before="360" w:after="360"/>${QUOTE_INDENT}`,
    ITALIC,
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
  // The words under a figure or over a table: Word's is blue or grey, small and italic.
  paragraph("Caption", "caption", 35, '<w:spacing w:after="200" w:line="240" w:lineRule="auto"/>', `${ITALIC}${size(18)}`),
  // A comment's text and its reference mark, which Word writes in these styles.
  paragraph("CommentText", "annotation text", 99, "", size(20), false),
  character("CommentReference", "annotation reference", 99, size(16)),
  // A footnote's and an endnote's text and reference mark, as Word adds them with a document's first note.
  ...(["Footnote", "Endnote"] as const).flatMap((kind): BuiltinStyle[] => [
    {
      ...paragraph(`${kind}Text`, `${kind.toLowerCase()} text`, 99, SINGLE, size(20), false),
      hidden: true,
    },
    {
      ...character(`${kind}Reference`, `${kind.toLowerCase()} reference`, 99, SUPERSCRIPT),
      hidden: true,
    },
  ]),
  // Word's look of a link, which it gives the words a person makes one.
  {
    ...character("Hyperlink", "Hyperlink", 99, `${LINK_COLOR}<w:u w:val="single"/>`),
    hidden: "used",
  },
  // Word's look of a form field's prompt until the field is filled.
  { ...character("PlaceholderText", "Placeholder Text", 99, '<w:color w:val="666666"/>'), hidden: true },
  character("Strong", "Strong", 22, BOLD),
  character("Emphasis", "Emphasis", 20, ITALIC),
  character("SubtleEmphasis", "Subtle Emphasis", 19, ITALIC),
  character("IntenseEmphasis", "Intense Emphasis", 21, `${BOLD}${ITALIC}`),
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
    sides: {},
    stops: [],
  };
  return displayName({ ...sheet, byId: new Map([[s.id, def]]) }, s.id, s.id);
}

/** Word's default size of heading 1 to 9, in half points: a heading added beside the file's own steps by these. */
const HEADING_HALF = [32, 26, 24, 22, 22, 22, 22, 21, 21];

/** The file's own style of this built-in name, by name, letter case aside; null for none. */
const own = (sheet: StyleSheet, name: string): StyleDef | null =>
  [...sheet.byId.values()].find(
    (d) => d.type === "paragraph" && (d.name ?? "").toLowerCase() === name,
  ) ?? null;

/** A style's own run properties along its chain, the default paragraph style's and the document's left out. */
const chainRun = (sheet: StyleSheet, id: string): RunProps =>
  styleChain(sheet, id)
    .filter((d) => d.id !== sheet.defaultParagraph)
    .reduce((acc, d) => mergeProps(acc, d.rPr), NO_PROPS);

/** The font and colour of `p` as markup, bold too when `weight`. */
function lookOf(p: RunProps, weight: boolean): { readonly fonts: string; readonly colour: string } {
  const slots = FONT_SLOTS.flatMap((slot) => {
    const ref = p.fonts?.[slot];
    if (ref === undefined) return [];
    return ["theme" in ref ? `w:${THEME_ATTRS[slot]}="${ref.theme}"` : `w:${slot}="${ref.face}"`];
  });
  const fonts = slots.length === 0 ? "" : `<w:rFonts ${slots.join(" ")}/>`;
  const colour = p.color === undefined || p.color === "auto" ? "" : `<w:color w:val="${p.color}"/>`;
  return { fonts: `${fonts}${weight && p.b === true ? BOLD : ""}`, colour };
}

/**
 * A built-in's look where the file has its family: heading n in the font, colour and weight of the file's nearest
 * other heading level, its size stepped from that level's as Word's sizes step; Subtitle in the font, colour and
 * alignment of the file's Title. Null where the file has none of the family, and the built-in keeps its own.
 */
function familyLook(sheet: StyleSheet, s: BuiltinStyle): { pPr: string; rPr: string } | null {
  const level = /^Heading([1-9])$/u.exec(s.id)?.[1];
  const slant = s.rPr.includes("<w:i/>") ? ITALIC : "";
  if (level !== undefined) {
    const n = Number(level);
    const near = [1, 2, 3, 4, 5, 6, 7, 8, 9]
      .filter((k) => k !== n && own(sheet, `heading ${k}`) !== null)
      .sort((a, b) => Math.abs(a - n) - Math.abs(b - n) || a - b)[0];
    const kin = near === undefined ? null : own(sheet, `heading ${near}`);
    if (near === undefined || kin === null) return null;
    const p = chainRun(sheet, kin.id);
    const { fonts, colour } = lookOf(p, true);
    const half = Number(p.sz);
    const from = HEADING_HALF[near - 1] ?? 22;
    const stepped = Number.isFinite(half) && half > 0;
    const sz = stepped ? size(Math.round((half * (HEADING_HALF[n - 1] ?? from)) / from)) : "";
    const kept = stepped ? "" : (/<w:sz [\s\S]*$/u.exec(s.rPr)?.[0] ?? "");
    return { pPr: s.pPr, rPr: `${fonts}${slant}${colour}${sz}${kept}` };
  }
  if (s.id === "Hyperlink" && sheet.linkColor !== undefined)
    return { pPr: s.pPr, rPr: s.rPr.replace("0563C1", sheet.linkColor) };
  const title = s.id === "Subtitle" ? own(sheet, "title") : null;
  if (title === null) return null;
  const { fonts, colour } = lookOf(chainRun(sheet, title.id), false);
  const align = styleParaProps(sheet, title.id).align;
  const jc = align === undefined ? "" : `<w:jc w:val="${align}"/>`;
  return { pPr: `${s.pPr}${jc}`, rPr: `${fonts}${slant}${colour}` };
}

/** The look its paragraphs give a heading style new to the document (ops/first-look.ts). */
export interface HandLook {
  /** Six hex digits; null for the body's colour. */
  readonly color: string | null;
  /** The colour's theme link, where the paragraph's colour is a theme colour. */
  readonly theme?: ThemeLink;
  readonly bold: boolean;
  readonly italic: boolean;
  /** Bold only to stand apart from the body, where its paragraphs' look would draw it as the body. */
  readonly apart?: true;
}

/** A w:color's theme link attributes, each named by `name`; "" for none. */
export function themeAttrs(name: (local: string) => string, theme: ThemeLink | undefined): string {
  if (theme === undefined) return "";
  const shade = theme.shade === undefined ? "" : ` ${name("themeShade")}="${theme.shade}"`;
  const tint = theme.tint === undefined ? "" : ` ${name("themeTint")}="${theme.tint}"`;
  return ` ${name("themeColor")}="${theme.color}"${shade}${tint}`;
}

/** The built-in in `hand`'s colour, weight and slant, its size its own, and no font: the body's. */
function handRun(s: BuiltinStyle, hand: HandLook): { rPr: string } {
  const rest = s.rPr.replace(BOLD, "").replace(ITALIC, "");
  const link = themeAttrs((local) => `w:${local}`, hand.theme);
  const colour = hand.color === null ? "" : `<w:color w:val="${hand.color}"${link}/>`;
  return { rPr: `${hand.bold ? BOLD : ""}${hand.italic ? ITALIC : ""}${colour}${rest}` };
}

/**
 * The style's w:style element, under the w prefix: a paragraph style based on and followed by the default paragraph
 * style, a table style but Normal Table based on the default table style; Normal Table the default when the document
 * has none. With
 * `hand`, a heading takes that look in place of its family's.
 */
export function builtinXml(
  sheet: StyleSheet,
  builtin: BuiltinStyle,
  hand: HandLook | null = null,
): string {
  const s = {
    ...builtin,
    ...(hand === null ? familyLook(sheet, builtin) : handRun(builtin, hand)),
  };
  const normal = s.type === "table" ? sheet.defaultTable : sheet.defaultParagraph;
  const val = (local: string, v: string): string => `<w:${local} w:val="${v}"/>`;
  const table = s.type === "table";
  // Normal Table is Word's root table style, based on none: based on a default that draws lines, it would draw them.
  const root = s.id === "TableNormal";
  const basedOn =
    s.type !== "character" && normal !== null && normal !== s.id && !root
      ? val("basedOn", normal)
      : "";
  const next = s.next && normal !== null ? val("next", normal) : "";
  const fallback = table && s.id === "TableNormal" && normal === null ? ' w:default="1"' : "";
  // Word lists Table Grid in its gallery and hides Normal Table until used; a paragraph style is in the style gallery.
  const shown = !table
    ? s.hidden !== undefined
      ? `${s.hidden === "used" ? "" : "<w:semiHidden/>"}<w:unhideWhenUsed/>`
      : "<w:qFormat/>"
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
