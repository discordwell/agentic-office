// A receipt's lines for each chart a batch changed: the chart as a read now shows it, each series with the colour
// it draws in by its theme name.
import { chartLines } from "@agentic-office/contracts/deck-view";
import type { AnchorId } from "@agentic-office/types";
import { bindDeckAnchors } from "../../core/anchors/deck-bind.ts";
import { chartColours } from "../../core/pieces/chart.ts";
import type { DeckState } from "../../core/pieces/index.ts";
import { pieceAt } from "../../core/pml/index.ts";
import type { Shown } from "./views.ts";

/**
 * Each chart the batch changed as a read now shows it, so the receipt shows its series after the change, each with
 * the colour it draws in by its theme name.
 */
export function chartsNow(anchors: readonly AnchorId[], after: Shown, next: DeckState): string[] {
  const bound = bindDeckAnchors(next.deck, next.anchors);
  return [...new Set(anchors)].flatMap((a) => {
    const u = after.unit(a);
    const p = u?.piece;
    if (u == null || p == null || p.anchor !== a || p.chart === null) return [];
    const n = bound.nodeOf(a);
    const slide = n === null ? undefined : next.deck.slides.find((s) => s.key === n.slide);
    const piece = slide === undefined || n === null ? null : pieceAt(slide.pieces, n.path);
    const colours = piece === null ? null : chartColours(next.doc, piece);
    return [
      `chart {${a}} on slide ${u.slide.number} now:`,
      ...chartLines(p.chart, "  ", colours ?? []),
    ];
  });
}
