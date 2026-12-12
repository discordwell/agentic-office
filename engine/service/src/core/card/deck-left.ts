// What the card names as left to fix: what the deck still shows that a person would fix and the tools can see,
// whether or not the turn touched it.
import type { FontMetricsSource } from "@agentic-office/contracts";
import { bindDeckAnchors } from "../anchors/deck-bind.ts";
import { geometryByAnchor } from "../deck-write/fit.ts";
import { chartAxisFlags } from "../pieces/chart.ts";
import { notesTwins } from "../pieces/twins.ts";
import { pieceAt } from "../pml/index.ts";
import type { DeckState } from "./deck-units.ts";

/**
 * Each picture the draft draws stretched, each slide whose notes repeat another's word for word, each chart whose
 * value axis draws bare numbers or, for bars, starts above zero, and each section that holds no slides.
 */
export function leftToFix(s: DeckState, fonts: FontMetricsSource): string[] {
  const bound = bindDeckAnchors(s.deck, s.anchors);
  const out: string[] = [];
  for (const [i, slide] of s.deck.slides.entries())
    for (const [anchor, g] of geometryByAnchor(s.deck, s.anchors, slide.key, fonts))
      for (const f of g.flags) {
        if (f.flag !== "stretched") continue;
        const n = bound.nodeOf(anchor);
        const p = n === null ? null : pieceAt(slide.pieces, n.path);
        out.push(
          `slide ${i + 1} picture "${p?.name ?? "picture"}" is stretched ${f.by.toFixed(2)} times ${f.wide ? "wide" : "tall"}`,
        );
      }
  for (const [i, n] of notesTwins(s.deck))
    out.push(`slide ${i + 1} notes repeat slide ${n}'s word for word`);
  for (const [i, slide] of s.deck.slides.entries())
    for (const f of [...chartAxisFlags(s.doc, slide).values()].flat())
      if (f.flag === "bare_axis")
        out.push(`slide ${i + 1} chart's value axis shows bare numbers such as ${f.shows}`);
      else if (f.flag === "axis_above_zero")
        out.push(
          `slide ${i + 1} chart's value axis starts ${f.starts === null ? "above zero" : `at ${f.starts}`}, not zero`,
        );
  for (const x of s.deck.sections)
    if (x.slides.length === 0) out.push(`section "${x.name}" holds no slides`);
  return out;
}
