// The generator's one style table: each style name is a cellXfs index, in this order, so a family names a style and
// the writer and the declaration agree on its index and its number format.
import { escAttr } from "../../reference/xml.ts";
import type { Base, Looks } from "./looks.ts";

export const STYLE_NAMES = [
  "normal",
  "code",
  "title",
  "header",
  "moneyInput",
  "money",
  "moneySigned",
  "percent",
  "percentInput",
  "total",
  "date",
  "integer",
  "decimal",
  "white",
  "italic",
  "totalPercent",
] as const;
export type StyleName = (typeof STYLE_NAMES)[number];

/** Custom number formats, from 164 as Excel numbers them. */
const NUM_FMTS: readonly (readonly [number, string])[] = [
  [164, "$#,##0"],
  [165, "$#,##0;($#,##0)"],
  [166, "0.0%"],
  [167, "yyyy-mm-dd"],
];
const BUILTIN: Readonly<Record<number, string>> = {
  0: "General",
  3: "#,##0",
  4: "#,##0.00",
  10: "0.00%",
  49: "@",
};

// [numFmtId, fontId, fillId, borderId] per style, in STYLE_NAMES order.
const XFS: Readonly<Record<StyleName, readonly [number, number, number, number]>> = {
  normal: [0, 0, 0, 0],
  code: [49, 0, 0, 0],
  title: [0, 2, 0, 0],
  header: [0, 1, 2, 0],
  moneyInput: [164, 3, 0, 0],
  money: [164, 0, 0, 0],
  moneySigned: [165, 0, 0, 0],
  percent: [166, 0, 0, 0],
  percentInput: [10, 3, 0, 0],
  total: [164, 1, 0, 1],
  date: [167, 0, 0, 0],
  integer: [3, 0, 0, 0],
  decimal: [4, 0, 0, 0],
  white: [0, 4, 0, 0],
  italic: [0, 5, 0, 0],
  totalPercent: [166, 1, 0, 1],
};

export const styleIndex = (name: StyleName): number => STYLE_NAMES.indexOf(name);

/** The number format code a style shows, as the bench's reader reports it. */
export function formatCode(name: StyleName): string {
  const id = XFS[name][0];
  return NUM_FMTS.find(([n]) => n === id)?.[1] ?? BUILTIN[id] ?? "General";
}

export const DXF_INDEX = { alert: 0, good: 1, bold: 2 } as const;

const font = (inner: string, size = 11): string =>
  `<font>${inner}<sz val="${size}"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>`;
const FONTS = [
  font(""),
  font("<b/>"),
  font("<b/>", 14),
  `<font><sz val="11"/><color rgb="FF0000FF"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>`,
  `<font><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>`,
  font("<i/>"),
];
const FILLS = [
  '<fill><patternFill patternType="none"/></fill>',
  '<fill><patternFill patternType="gray125"/></fill>',
  '<fill><patternFill patternType="solid"><fgColor rgb="FFD9E1F2"/><bgColor indexed="64"/></patternFill></fill>',
];
const BORDERS = [
  "<border><left/><right/><top/><bottom/><diagonal/></border>",
  '<border><left/><right/><top style="thin"><color indexed="64"/></top><bottom/><diagonal/></border>',
];
const DXFS = [
  '<dxf><font><color rgb="FF9C0006"/></font><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf>',
  '<dxf><font><color rgb="FF006100"/></font><fill><patternFill><bgColor rgb="FFC6EFCE"/></patternFill></fill></dxf>',
  "<dxf><font><b/></font></dxf>",
];

function xf([numFmt, fontId, fill, border]: readonly [number, number, number, number]): string {
  const applies = [
    numFmt === 0 ? "" : ' applyNumberFormat="1"',
    fontId === 0 ? "" : ' applyFont="1"',
    fill === 0 ? "" : ' applyFill="1"',
    border === 0 ? "" : ' applyBorder="1"',
  ].join("");
  return `<xf numFmtId="${numFmt}" fontId="${fontId}" fillId="${fill}" borderId="${border}" xfId="0"${applies}/>`;
}

/** The fixed table's sizes, after which a book's own looks are numbered. */
export const BASE: Base = {
  fonts: FONTS.length,
  fills: FILLS.length,
  borders: BORDERS.length,
  xfs: STYLE_NAMES.length,
  dxfs: DXFS.length,
  numFmt: 168,
};

export function stylesXml(decl: string, main: string, looks?: Looks): string {
  const more = looks?.extra();
  const numFmts = [...NUM_FMTS, ...(more?.numFmts ?? [])];
  const fonts = [...FONTS, ...(more?.fonts ?? [])];
  const fills = [...FILLS, ...(more?.fills ?? [])];
  const borders = [...BORDERS, ...(more?.borders ?? [])];
  const xfs = [...STYLE_NAMES.map((n) => xf(XFS[n])), ...(more?.xfs ?? [])];
  const dxfs = [...DXFS, ...(more?.dxfs ?? [])];
  return [
    `${decl}<styleSheet xmlns="${main}">`,
    `<numFmts count="${numFmts.length}">${numFmts.map(([id, code]) => `<numFmt numFmtId="${id}" formatCode="${escAttr(code)}"/>`).join("")}</numFmts>`,
    `<fonts count="${fonts.length}">${fonts.join("")}</fonts>`,
    `<fills count="${fills.length}">${fills.join("")}</fills>`,
    `<borders count="${borders.length}">${borders.join("")}</borders>`,
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>',
    `<cellXfs count="${xfs.length}">${xfs.join("")}</cellXfs>`,
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>',
    `<dxfs count="${dxfs.length}">${dxfs.join("")}</dxfs>`,
    '<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>',
    "</styleSheet>",
  ].join("");
}
