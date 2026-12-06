// What a write's result says about fit: one FitFact per changed box, with the status it had in the draft before the
// write, and every overlap and off-slide edge marked added where the draft before lacked it. The facts come from
// core/pieces' slide geometry, so a read and a write say the same of a box.
import type { FitFact, FontMetricsSource } from "@agentic-office/contracts";
import type { AnchorId, AnchorMap, DeckAnchorEntry, SlideKey } from "@agentic-office/types";
import { bindDeckAnchors } from "../anchors/deck-bind.ts";
import { geometryKey, slideGeometry, type PieceGeometry } from "../pieces/geometry.ts";
import type { DeckModel } from "../pml/index.ts";

/** Every piece's geometry on a slide of the deck, by anchor. */
export function geometryByAnchor(
  deck: DeckModel,
  anchors: AnchorMap<DeckAnchorEntry>,
  slide: SlideKey,
  fonts: FontMetricsSource,
): Map<AnchorId, PieceGeometry> {
  const bound = bindDeckAnchors(deck, anchors);
  const i = deck.slides.findIndex((s) => s.key === slide);
  const s = deck.slides[i];
  const out = new Map<AnchorId, PieceGeometry>();
  if (s === undefined) return out;
  const anchorOf = (path: readonly number[]): AnchorId | null =>
    bound.anchorOf(s.key, path.length > 1 ? "member" : "piece", path);
  const g = slideGeometry(deck, s, i + 1, fonts, anchorOf);
  for (const n of bound.nodes) {
    if (n.slide !== s.key || (n.kind !== "piece" && n.kind !== "member")) continue;
    const a = anchorOf(n.path);
    const hit = g.get(geometryKey(n.path));
    if (a !== null && hit !== undefined) out.set(a, hit);
  }
  return out;
}

/** The fit facts of the changed pieces in the draft after, against the draft before. */
export function fitFacts(
  before: { readonly deck: DeckModel; readonly anchors: AnchorMap<DeckAnchorEntry> },
  after: { readonly deck: DeckModel; readonly anchors: AnchorMap<DeckAnchorEntry> },
  changed: ReadonlyMap<SlideKey, ReadonlySet<AnchorId>>,
  fonts: FontMetricsSource,
): FitFact[] {
  const out: FitFact[] = [];
  for (const [slide, pieces] of changed) {
    const was = before.deck.slides.some((s) => s.key === slide)
      ? geometryByAnchor(before.deck, before.anchors, slide, fonts)
      : new Map<AnchorId, PieceGeometry>();
    const now = geometryByAnchor(after.deck, after.anchors, slide, fonts);
    for (const anchor of pieces) {
      const fit = now.get(anchor)?.fit ?? null;
      if (fit === null) continue;
      const old = was.get(anchor)?.fit ?? null;
      out.push({
        ...fit,
        before: old?.status ?? null,
        overlaps: fit.overlaps.map((o) => ({
          ...o,
          added: !(old?.overlaps.some((x) => x.other === o.other) ?? false),
        })),
        offSlide: fit.offSlide === null ? null : { ...fit.offSlide, added: old?.offSlide == null },
      });
    }
  }
  return out;
}
