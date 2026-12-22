// The deck starter's own table style, its default: thin rules between the rows and none between the columns, a header
// in bold on the pale colour the starter's takeaway band has, over a rule in accent1, and white under every row, so
// that the words read on a dark slide too. A total row has a rule over it, and it, a first and a last column marked in
// a table's design are bold. Every colour is a scheme reference, so the style follows the theme.
const A = "http://schemas.openxmlformats.org/drawingml/2006/main";

/** Its id, fixed so that a starter gives the same bytes every time and a new table is known to be in it. */
export const STARTER_STYLE_ID = "{5B7C1E94-2D3A-4F60-8A17-C94E6D20B3F5}";

const clr = (slot: string, mods = ""): string =>
  `<a:solidFill><a:schemeClr val="${slot}">${mods}</a:schemeClr></a:solidFill>`;
/** A light grey of the text colour. */
const RULE = '<a:lumMod val="25000"/><a:lumOff val="75000"/>';
const line = (w: number, slot: string, mods = ""): string =>
  `<a:ln w="${w}" cmpd="sng">${clr(slot, mods)}</a:ln>`;
const NONE = "<a:ln><a:noFill/></a:ln>";
const THIN = line(9525, "dk1", RULE);

type Edge = "left" | "right" | "top" | "bottom" | "insideH" | "insideV";
const edges = (of: Partial<Record<Edge, string>>): string =>
  `<a:tcBdr>${Object.entries(of)
    .map(([e, ln]) => `<a:${e}>${ln}</a:${e}>`)
    .join("")}</a:tcBdr>`;
const words = (slot: string, bold = false): string =>
  `<a:tcTxStyle${bold ? ' b="on"' : ""}><a:fontRef idx="minor"><a:prstClr val="black"/></a:fontRef><a:schemeClr val="${slot}"/></a:tcTxStyle>`;
const part = (name: string, text: string, borders: string, slot: string | null = null): string =>
  `<a:${name}>${text}<a:tcStyle>${borders}${slot === null ? "" : `<a:fill>${clr(slot)}</a:fill>`}</a:tcStyle></a:${name}>`;

const BOLD = words("dk1", true);
const STYLE = [
  `<a:tblStyle styleId="${STARTER_STYLE_ID}" styleName="Ruled Table - Accent 1">`,
  part("wholeTbl", words("dk1"), edges({ left: NONE, right: NONE, top: NONE, bottom: THIN, insideH: THIN, insideV: NONE }), "lt1"),
  part("lastCol", BOLD, "<a:tcBdr/>"),
  part("firstCol", BOLD, "<a:tcBdr/>"),
  part("lastRow", BOLD, edges({ top: line(12_700, "accent1") })),
  part("firstRow", words("dk2", true), edges({ bottom: line(19_050, "accent1") }), "lt2"),
  "</a:tblStyle>",
].join("");

/** ppt/tableStyles.xml with that style alone, the deck's default. */
export const TABLE_STYLES: string = `<a:tblStyleLst xmlns:a="${A}" def="${STARTER_STYLE_ID}">${STYLE}</a:tblStyleLst>`;
