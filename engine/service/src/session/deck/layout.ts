// A deck draft as doc.render reads it: each slide's anchor, number and visibility, its top-level text pieces in
// spTree order with their boxes in points and core/fit's measure, and every anchor of its units. A rotated piece
// or vertical text is left out: its box does not bound its drawn lines.
import type { FontMetricsSource, RefusalReason } from "@agentic-office/contracts";
import { checkAnchor } from "@agentic-office/types";
import { anchorFate } from "../../core/anchors/index.ts";
import { bindDeckAnchors } from "../../core/anchors/deck-bind.ts";
import { geometryByAnchor } from "../../core/deck-write/fit.ts";
import type { DeckState } from "../../core/pieces/index.ts";
import { comeByClicks, type PieceModel } from "../../core/pml/index.ts";
import type { DeckLayout, DeckPiece } from "../../render/deck-types.ts";

const EMU_PER_POINT = 12_700;

function pieceText(p: PieceModel): string {
  return (p.text?.paragraphs ?? [])
    .map((para) =>
      para.runs.map((r) => (r.kind === "text" || r.kind === "field" ? r.text : " ")).join(""),
    )
    .join(" ");
}

const drawnStraight = (p: PieceModel): boolean =>
  p.rotation === 0 && (p.text?.bodyPr.vert ?? null) === null;
const FOOTERS = new Set(["dt", "ftr", "sldNum"]);

export function deckLayout(state: DeckState, fonts: FontMetricsSource): DeckLayout {
  const bound = bindDeckAnchors(state.deck, state.anchors);
  const slides = state.deck.slides.map((s, i) => {
    const fits = geometryByAnchor(state.deck, state.anchors, s.key, fonts);
    const pieces = s.pieces.flatMap((p, k): DeckPiece[] => {
      const anchor = bound.anchorOf(s.key, "piece", [k]);
      if (anchor === null || p.text === null || !drawnStraight(p)) return [];
      const fit = fits.get(anchor)?.fit ?? null;
      const grew = fit !== null && typeof fit.autofit === "object" && "grew" in fit.autofit;
      const box = {
        x0: p.box.x / EMU_PER_POINT,
        top: p.box.y / EMU_PER_POINT,
        x1: (p.box.x + p.box.w) / EMU_PER_POINT,
        bottom: (p.box.y + p.box.h) / EMU_PER_POINT,
      };
      const grows = grew || p.text.bodyPr.autofit?.kind === "grow";
      const footer = FOOTERS.has(p.placeholder?.type ?? "");
      return [{ anchor, text: pieceText(p), box, fit: fit?.status ?? null, grows, footer }];
    });
    const anchors = bound.nodes.flatMap((n) => {
      const a = n.slide === s.key ? bound.anchorOf(n.slide, n.kind, n.path) : null;
      return a === null ? [] : [a];
    });
    return {
      anchor: bound.anchorOf(s.key, "slide", []) ?? "",
      number: i + 1,
      hidden: s.hidden,
      clicks: comeByClicks(state.doc, s),
      pieces,
      anchors,
    };
  });
  return { slides };
}

/** An anchor a doc.render call names, checked against the deck: a unit it binds, or anchor_not_found with its fate. */
export function deckAnchor(
  state: DeckState,
  text: string,
):
  | { readonly ok: true; readonly anchor: string }
  | { readonly ok: false; readonly reason: RefusalReason } {
  const parsed = checkAnchor(text);
  if (!parsed.ok)
    return {
      ok: false,
      reason: { code: "anchor_malformed", given: text, why: parsed.reason, didYouMean: [] },
    };
  if (bindDeckAnchors(state.deck, state.anchors).nodeOf(parsed.anchor) !== null)
    return { ok: true, anchor: parsed.anchor };
  const fate = anchorFate(parsed.anchor, state.anchors, new Map());
  return {
    ok: false,
    reason: { code: "anchor_not_found", anchor: parsed.anchor, fate, candidates: [] },
  };
}
