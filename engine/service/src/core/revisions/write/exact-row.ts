// A new row of exact height gives its cells no padding below their words: Word draws such a row as its height plus
// the largest bottom padding of its cells (MS-OI29500 2.1.180 d), LibreOffice as its height, so with none both draw
// it as high as asked.

/** CT_TcPr's children that come after w:tcMar (ECMA-376 17.4.70). */
const AFTER_MARGINS = [
  "textDirection",
  "tcFitText",
  "vAlign",
  "hideMark",
  "headers",
  "cellIns",
  "cellDel",
  "cellMerge",
  "tcPrChange",
];

/**
 * A cell's w:tcPr children `props`, as markup, with a w:bottom of 0 in its w:tcMar: in place of the one it had, in
 * CT_TcMar's order (top, start, bottom, end), or in a w:tcMar of its own in CT_TcPr's order.
 */
export function noRoomBelow(w: { readonly el: (local: string) => string }, props: string): string {
  const tag = (local: string): string => w.el(local).replace(/[.*+?^${}()|[\]\\]/gu, "\\$&");
  const zero = `<${w.el("bottom")} ${w.el("w")}="0" ${w.el("type")}="dxa"/>`;
  const margins = (sides: string): string => `<${w.el("tcMar")}>${sides}</${w.el("tcMar")}>`;
  const own = new RegExp(`<${tag("tcMar")}\\s*/>|<${tag("tcMar")}>([\\s\\S]*?)</${tag("tcMar")}>`, "u").exec(props);
  if (own !== null) {
    const sides = (own[1] ?? "").replace(new RegExp(`<${tag("bottom")}\\b[^>]*>`, "u"), "");
    const end = new RegExp(`<(?:${tag("end")}|${tag("right")})\\b`, "u").exec(sides);
    const at = end === null ? sides.length : end.index;
    const mar = margins(`${sides.slice(0, at)}${zero}${sides.slice(at)}`);
    return `${props.slice(0, own.index)}${mar}${props.slice(own.index + own[0].length)}`;
  }
  const later = new RegExp(`<(?:${AFTER_MARGINS.map(tag).join("|")})\\b`, "u").exec(props);
  const at = later === null ? props.length : later.index;
  return `${props.slice(0, at)}${margins(zero)}${props.slice(at)}`;
}
