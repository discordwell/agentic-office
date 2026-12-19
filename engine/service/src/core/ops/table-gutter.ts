// A table's gutter: the room between its columns' words, written as the table's own left and right cell margins, each
// half of it, in its w:tblCellMar (ECMA-376 Part 1 17.4.42), whose sides top, left, bottom and right are each optional
// and come in that order, as a Word file writes them: <w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108"
// w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar>. Its top and bottom
// stay as the table had them; a table with no margins of its own takes its style's there.
import { attr, child, type Named } from "../wml/index.ts";
import type { wAt } from "../revisions/write/xml.ts";

type W = ReturnType<typeof wAt>;

const SIDE = /<((?:\w+:)?)(top|start|left|bottom|end|right)\b[^>]*\/>/gu;

/**
 * The w:tblCellMar markup `mar` ("" for none) with its left and right each half of `gutter` points; null takes its
 * left and right off. "" where no side is left.
 */
export function withGutter(w: W, mar: string, gutter: number | null): string {
  const sides = new Map([...mar.matchAll(SIDE)].map((m) => [m[2] ?? "", m[0]]));
  const half = (name: string): string =>
    gutter === null
      ? ""
      : `<${w.el(name)} ${w.el("w")}="${Math.round(gutter * 10)}" ${w.el("type")}="dxa"/>`;
  const all = [sides.get("top") ?? "", half("left"), sides.get("bottom") ?? "", half("right")];
  const inner = all.join("");
  return inner === "" ? "" : `<${w.el("tblCellMar")}>${inner}</${w.el("tblCellMar")}>`;
}

/** One side of a w:tblCellMar `mar` in twentieths of a point, by its names; null where it sets none in dxa. */
function sideOf(n: Named, mar: number, names: readonly string[]): number | null {
  for (const name of names) {
    const el = mar < 0 ? -1 : child(n, mar, name);
    if (el < 0) continue;
    const type = attr(n, el, "w", "type") ?? "dxa";
    const value = Number(attr(n, el, "w", "w"));
    if (type === "dxa" && Number.isFinite(value)) return value;
  }
  return null;
}

/** Word's left and right cell margin in its built-in table styles, 0.075 in, in twentieths of a point. */
const WORD_SIDE = 108;

/**
 * The gutter table `tbl`'s own cell margins give it, in points: where it sets its left and right alike and other than
 * Word's; null for none.
 */
export function tableGutter(n: Named, tbl: number): number | null {
  const mar = child(n, child(n, tbl, "w:tblPr"), "w:tblCellMar");
  const left = sideOf(n, mar, ["w:left", "w:start"]);
  const right = sideOf(n, mar, ["w:right", "w:end"]);
  if (left === null || left !== right || left === WORD_SIDE) return null;
  return Math.round(left) / 10;
}
