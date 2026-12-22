// A table's look words on its line, read back from the document: the rows kept on one page, every row but the last kept
// with the next, or its last rows kept, the row before the last kept with the last, its rows not split, each whole on a
// page, the cells' space before and after, every cell kept with the next, the last row too, its grid columns' widths,
// its whole width where it is a share of the text width or other than its columns' sum, its columns fixed, its gutter,
// where its own cell margins set one, and no lines, where its own borders take off its style's: the style's name alone
// reads as its lines. A line that hid them would be written again with them, and the save would refuse them as changing
// nothing (diff/looks.ts reads them).
import { gutterWord, tableWidthWord, widthsWord } from "@agentic-office/contracts/marks";
import { drawsInside } from "../../../core/ops/table-cell-looks.ts";
import { tableGutter } from "../../../core/ops/table-gutter.ts";
import {
  attr,
  bordersText,
  child,
  gridWidths,
  readBorders,
  type Borders,
  type Named,
  type WPara,
  type WRow,
  type WTable,
} from "../../../core/index.ts";
import { TABLE_LOOK } from "../parse/table-words.ts";
import type { SharedSpace } from "./look-words.ts";

const parasOf = (r: WRow): WPara[] =>
  r.cells.flatMap((c) => c.blocks.flatMap((b) => (b.k === "p" ? [b] : [])));

/** A table of more cell paragraphs than this shows a space most of them state on none of them. */
const FEW = 12;

/**
 * The space a table's cell paragraphs state alike, by each of them: what no one cell's [ ] shows. In a small table that
 * is what they all state, in a larger one what more than half do, or most of its cells would show one look.
 */
export function sharedSpaces(t: WTable): (readonly [WPara, SharedSpace])[] {
  const all = t.rows.flatMap(parasOf);
  const need = all.length > FEW ? all.length / 2 : Math.max(1, all.length - 1);
  const same = (k: keyof SharedSpace): SharedSpace => {
    const count = new Map<number, number>();
    for (const { para } of all) {
      const x = para[k];
      if (x !== undefined) count.set(x, (count.get(x) ?? 0) + 1);
    }
    const most = [...count].find(([, n]) => n > need);
    return most === undefined ? {} : { [k]: most[0] };
  };
  const shared = { ...same("before"), ...same("after"), ...same("line") };
  return all.map((p) => [p, shared]);
}

/** Twentieths of a point as points, to a tenth. */
const points = (twips: number): string => String(Math.round(twips / 2) / 10);

/**
 * The table's whole width, fixed layout and gutter as words: a w:tblW of a percent, or of points its grid does not sum
 * to.
 */
function laidWords(n: Named, t: WTable, grid: readonly number[]): string[] {
  const tblPr = child(n, t.at, "w:tblPr");
  const tblW = child(n, tblPr, "w:tblW");
  const type = tblW < 0 ? null : (attr(n, tblW, "w", "type") ?? "dxa");
  const raw = tblW < 0 ? "" : (attr(n, tblW, "w", "w") ?? "");
  const value = Number.parseFloat(raw);
  const sum = grid.reduce((a, b) => a + b, 0);
  const width =
    type === "pct" && value > 0
      ? tableWidthWord({ percent: raw.endsWith("%") ? value : value / 50 })
      : type === "dxa" && value > 0 && Math.abs(value - sum) > 20
        ? tableWidthWord({ points: Math.round(value / 2) / 10 })
        : null;
  const layout = child(n, tblPr, "w:tblLayout");
  const fixed = layout >= 0 && attr(n, layout, "w", "type") === "fixed";
  const gutter = tableGutter(n, t.at);
  return [
    ...(width === null ? [] : [width]),
    ...(fixed ? ["fixed columns"] : []),
    ...(gutter === null ? [] : [gutterWord(gutter)]),
  ];
}

/** The table's own borders, over those of its style, draw no line, and no cell or row of it draws one. */
function noLines(n: Named, t: WTable, style: Borders): boolean {
  const own = child(n, child(n, t.at, "w:tblPr"), "w:tblBorders");
  if (own < 0 || drawsInside(n, t)) return false;
  return bordersText({ ...style, ...readBorders(n, own) }) === "no borders";
}

/** Whether every paragraph of a row keeps with the next by its own properties. */
export function keeps(r: WRow): boolean {
  const ps = parasOf(r);
  return ps.length > 0 && ps.every((p) => p.para.keepNext === true);
}

/**
 * `widths`: the line shows its columns' widths, its whole width, fixed columns and no lines, where lines show faces
 * (ao); `style`: the borders its style draws.
 */
export function tableLookWords(
  n: Named,
  t: WTable,
  widths: boolean,
  style: Borders = {},
): string[] {
  // Every row kept, the last too, keeps the table with the paragraph after it: its cells' keep with next.
  const withNext = t.rows.length > 0 && t.rows.every(keeps);
  const kept = !withNext && t.rows.length > 1 && t.rows.slice(0, -1).every(keeps);
  // The row before the last kept with the last, the rows above it not all kept.
  const pen = t.rows.at(-2);
  const last = !withNext && !kept && pen !== undefined && keeps(pen);
  const all = t.rows.flatMap(parasOf);
  // The cells' space before and after, each where every cell paragraph states the same, more than none.
  const spaced = (side: "before" | "after"): string[] => {
    const x = all[0]?.para[side];
    return x !== undefined && x > 0 && all.every((p) => p.para[side] === x)
      ? [`cells ${points(x)} pt ${side}`]
      : [];
  };
  const grid = widths ? gridWidths(n, t.at) : [];
  return [
    ...(kept ? ["kept on one page"] : []),
    ...(last ? ["last rows kept"] : []),
    ...(t.rows.length > 0 && t.rows.every((r) => r.whole) ? [TABLE_LOOK.whole] : []),
    ...spaced("before"),
    ...spaced("after"),
    ...(withNext ? ["cells keep with next"] : []),
    ...(widths && noLines(n, t, style) ? [TABLE_LOOK.noLines] : []),
    ...(widths ? laidWords(n, t, grid) : []),
    ...(grid.length === 0 ? [] : [widthsWord(grid.map((x) => Math.round(x / 20)))]),
  ];
}
