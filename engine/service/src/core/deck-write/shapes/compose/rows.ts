// How tall a composed op's rows are drawn, and where they start. A row's height is what its fullest part needs; a table
// or a chart takes the area's height left. Where the op has the slide's content area to itself, its cards take some of
// that height as air over and under their words, no more, as cards grown further read as half empty; and the block
// stands a little above the middle of what is then left, as one put there by hand, where one at the area's top left
// the slide's lower half empty. A card part fills its row's height, its words centred down its cards (draw.ts), and a
// panel (a part's lone card beside others) grows its type to it (panels.ts).
import { shapeOf } from "./grid.ts";
import { IN } from "./looks.ts";
import { isFrame, isSteps, type RowSized } from "./model.ts";
import type { Sized } from "./needs.ts";

/** A part's lone card in a row with a part of several pieces, a timeline, a table or a chart. */
export function isPanel(s: Sized, row: RowSized): boolean {
  if (s.part.pieces.length !== 1) return false;
  return row.parts.some((o) => o !== s && (isFrame(o) || isSteps(o) || o.part.pieces.length > 1));
}

/**
 * Each row's height: what it needs, and for a row with a table or a chart a share of `left`, by the rows' shares when
 * any row sends one, else in proportion to their needs.
 */
export function rowHeights(rows: readonly RowSized[], left: number): number[] {
  const shared = rows.some((r) => r.share !== null);
  const weights = rows.map((r) =>
    r.parts.some((s) => isFrame(s)) ? (shared ? (r.share ?? 0) : r.natural) : 0,
  );
  const total = weights.reduce((a, w) => a + w, 0);
  return rows.map((r, i) => r.natural + (total > 0 ? (left * (weights[i] ?? 0)) / total : 0));
}

/** The most a card stands taller than its words and its padding need. */
const MOST_AIR = 0.5 * IN;
/** The share of the height a block leaves that goes over it: a little less than under it. */
const OVER = 0.4;

/** How many cards a row stacks: its tallest grid or column; 0 for a timeline, a table or a chart. */
const stacked = (r: RowSized): number =>
  Math.max(0, ...r.parts.map((s) => (isFrame(s) || isSteps(s) ? 0 : shapeOf(s.part).rows)));

/** The rows of a block with the slide's content area to itself, `left` higher than they need: their heights and where they start. */
export function inArea(
  rows: readonly RowSized[],
  left: number,
): { readonly heights: readonly number[]; readonly over: number } {
  const heights = rowHeights(rows, left);
  if (rows.some((r) => r.parts.some((s) => isFrame(s)))) return { heights, over: 0 };
  const cards = rows.reduce((n, r) => n + stacked(r), 0);
  const each = cards === 0 ? 0 : Math.min(MOST_AIR, left / cards);
  return {
    heights: rows.map((r, i) => (heights[i] ?? r.natural) + each * stacked(r)),
    over: Math.round((left - each * cards) * OVER),
  };
}
