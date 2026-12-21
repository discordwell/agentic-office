// Additions to the parts of a Word file ao has just written, whose shape is known: one w: prefix, no nested paragraph.
// What the folder's lines have no word for (a list's levels, a direction) is put into the finished markup here, each
// element in the order the schema has it (ECMA-376 Part 1 17.3.1.26, 17.3.2.28, 17.6.17).

/** What stands after each of these in a paragraph's properties. */
const PARAGRAPH = [
  ...["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr", "suppressLineNumbers"],
  ...["pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE"],
  ...["autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents"],
  ...["suppressOverlap", "jc", "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle"],
  ...["rPr", "sectPr", "pPrChange"],
];
const after = (name: string): RegExp =>
  new RegExp(`<w:(?:${PARAGRAPH.slice(PARAGRAPH.indexOf(name) + 1).join("|")})\\b`, "u");
export const AFTER_NUMBERING: RegExp = after("numPr");
export const AFTER_BIDI: RegExp = after("bidi");
export const AFTER_RTL: RegExp = /<w:(?:cs|em|lang|eastAsianLayout|specVanish|oMath|rPrChange)\b/u;
export const AFTER_SECTION_BIDI: RegExp = /<w:(?:rtlGutter|docGrid|printerSettings|sectPrChange)\b/u;

/** `xml` put into an element's content before the first of what the schema has after it. */
export function placed(content: string, xml: string, next: RegExp): string {
  const at = next.exec(content)?.index ?? content.length;
  return `${content.slice(0, at)}${xml}${content.slice(at)}`;
}

/** A paragraph with its properties' content passed through `edit`. */
export function inProperties(p: string, edit: (own: string) => string): string {
  const m = /^(<w:p(?: [^>]*)?>)(?:<w:pPr>([\s\S]*?)<\/w:pPr>)?/u.exec(p);
  if (m === null) return p;
  const inner = edit(m[2] ?? "");
  return `${m[1]}${inner === "" ? "" : `<w:pPr>${inner}</w:pPr>`}${p.slice(m[0].length)}`;
}
