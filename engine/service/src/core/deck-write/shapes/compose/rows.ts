// How tall a composed op's rows are drawn: each row has what it needs, then a share of the area's height left, but
// only as far as one of its parts can use it. Cards grow to GROW times the height their text needs: past that the
// space under the words shows and a card reads as half empty. A table or a chart uses any height, a timeline none,
// and a panel (a part's lone card beside other parts) fills whatever its row has, its words centred down it, so it
// never sets the row's height. What no row can use is `spare`: draw.ts puts half above the block and half below, so
// the block sits centred in the area.
import { gapOf, shapeOf } from "./grid.ts";
import { GAP } from "./looks.ts";
import { isFrame, isSteps, type RowSized } from "./model.ts";
import type { Sized } from "./needs.ts";

/** The most a card is drawn past the height its text needs. */
export const GROW = 1.2;

/** A part's lone card in a row with a part of several pieces, a timeline, a table or a chart. */
export function isPanel(s: Sized, row: RowSized): boolean {
  if (s.part.pieces.length !== 1) return false;
  return row.parts.some((o) => o !== s && (isFrame(o) || isSteps(o) || o.part.pieces.length > 1));
}

/** The most height a card part can use: its cards at GROW times what their text needs. */
export function usable(s: Sized, sent: number | null | undefined): number {
  const { rows } = shapeOf(s.part);
  return s.title + s.overhang + rows * s.card * GROW + (rows - 1) * gapOf(s.part, sent, GAP);
}

/** The most height a row can use: its title, and the most any of its parts can use. */
function rowCap(row: RowSized, sent: number | null | undefined): number {
  const most = row.parts.map((s) => {
    if (isFrame(s)) return Number.POSITIVE_INFINITY;
    if (isSteps(s) || isPanel(s, row)) return s.natural;
    return usable(s, sent);
  });
  return row.titleH + Math.max(0, ...most);
}

/**
 * Each row's height: what it needs, and its share of `left`, by the rows' shares when any row sends one, else in
 * proportion to their needs, a row that reaches its cap giving the rest to the others; and what no row could use.
 */
export function rowHeights(
  rows: readonly RowSized[],
  left: number,
  sent: number | null | undefined,
): { readonly hs: number[]; readonly spare: number } {
  const shared = rows.some((r) => r.share !== null);
  const weights = rows.map((r) => (shared ? (r.share ?? 0) : r.natural));
  const caps = rows.map((r) => rowCap(r, sent));
  const hs = rows.map((r) => r.natural);
  let spare = left;
  let open = rows.map((_, i) => (weights[i] ?? 0) > 0 && (hs[i] ?? 0) < (caps[i] ?? 0));
  while (spare >= 1 && open.some((x) => x)) {
    const total = weights.reduce((a, w, i) => a + (open[i] === true ? w : 0), 0);
    let used = 0;
    for (const [i, w] of weights.entries()) {
      if (open[i] !== true) continue;
      const give = Math.min((caps[i] ?? 0) - (hs[i] ?? 0), (spare * w) / total);
      hs[i] = (hs[i] ?? 0) + give;
      used += give;
    }
    spare -= used;
    open = open.map((o, i) => o && (hs[i] ?? 0) < (caps[i] ?? 0) - 1);
    if (used < 1) break;
  }
  return { hs, spare: Math.max(0, spare) };
}
