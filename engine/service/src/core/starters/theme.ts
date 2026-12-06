// The theme part a starter writes (ECMA-376 Part 1): a deck's starter theme, and the default Office theme a new
// workbook carries, since a viewer resolves a theme colour or face only through the file's theme part and
// LibreOffice draws nothing for a colour it cannot resolve.
import { BODY_FACE, type DeckThemeSpec } from "./pptx-themes.ts";

const A = "http://schemas.openxmlformats.org/drawingml/2006/main";

/** A theme's name, its colour scheme in clrScheme order, and its heading face; text is always Calibri. */
export type StarterTheme = Pick<DeckThemeSpec, "name" | "colors"> & { readonly heading: string };

/** The default Office theme's colours and faces, as Excel's own new workbook carries them. */
export const OFFICE_THEME: StarterTheme = {
  name: "Office Theme",
  colors: [
    ["dk1", "000000"],
    ["lt1", "FFFFFF"],
    ["dk2", "44546A"],
    ["lt2", "E7E6E6"],
    ["accent1", "4472C4"],
    ["accent2", "ED7D31"],
    ["accent3", "A5A5A5"],
    ["accent4", "FFC000"],
    ["accent5", "5B9BD5"],
    ["accent6", "70AD47"],
    ["hlink", "0563C1"],
    ["folHlink", "954F72"],
  ],
  heading: "Calibri Light",
};

const three = (one: string): string => one.repeat(3);
const PH_FILL = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';

/** A theme part. PowerPoint wants three entries in each of the format scheme's lists. */
export function themeXml(t: StarterTheme, name: string): string {
  const colors = t.colors.map(([slot, rgb]) => `<a:${slot}><a:srgbClr val="${rgb}"/></a:${slot}>`);
  const face = (f: string): string =>
    `<a:latin typeface="${f}"/><a:ea typeface=""/><a:cs typeface=""/>`;
  return [
    `<a:theme xmlns:a="${A}" name="${name}"><a:themeElements>`,
    `<a:clrScheme name="${t.name}">${colors.join("")}</a:clrScheme>`,
    `<a:fontScheme name="${t.name}"><a:majorFont>${face(t.heading)}</a:majorFont><a:minorFont>${face(BODY_FACE)}</a:minorFont></a:fontScheme>`,
    `<a:fmtScheme name="${t.name}">`,
    `<a:fillStyleLst>${three(PH_FILL)}</a:fillStyleLst>`,
    `<a:lnStyleLst>${three(`<a:ln w="9525">${PH_FILL}</a:ln>`)}</a:lnStyleLst>`,
    `<a:effectStyleLst>${three("<a:effectStyle><a:effectLst/></a:effectStyle>")}</a:effectStyleLst>`,
    `<a:bgFillStyleLst>${three(PH_FILL)}</a:bgFillStyleLst>`,
    "</a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>",
  ].join("");
}
