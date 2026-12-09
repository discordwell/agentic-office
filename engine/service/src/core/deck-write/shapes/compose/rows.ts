// How tall a composed op's rows are drawn. A row's height is what its fullest part needs: a part's cards are as tall as
// its fullest card's words and padding, as cards grown past that read as half empty. Only a table or a chart takes
// height past its need, from the area's height left; a card part beside others fills its row's height, its words
// centred down its cards (draw.ts), and a panel (a part's lone card beside them) grows its type to it (panels.ts).
// What no row takes, draw.ts leaves under the block: a band of the content area that the save's receipt names.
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
