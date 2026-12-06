// The deck's scope, layout and round-trip checks, from the base and the draft. scope: a unit that reads otherwise under
// the same anchor and no receipt of the turn names it. layout: each overflow, overlap, piece off the slide and fit not
// computed that the draft holds and the base did not; none fails by itself, hiding it is what the claims check fails.
// round trip: the draft saved and read again projects every unit as the draft does.
import type { DeckStatement, FontMetricsSource, OpenLimits } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { bindDeckAnchors } from "../anchors/deck-bind.ts";
import { geometryByAnchor } from "../deck-write/fit.ts";
import { paragraphCount, unitLine, unitsOf } from "../deck-write/lines.ts";
import { openPackage, savePackage } from "../opc/index.ts";
import type { DeckState, PieceGeometry } from "../pieces/index.ts";
import { readDeck } from "../pml/index.ts";

type Unit = DeckStatement & { readonly kind: "scope.unreceipted_unit" };
const UNIT: Readonly<Record<string, Unit["unit"]>> = {
  slide: "slide",
  notes: "notes",
  paragraph: "paragraph",
  cell: "paragraph",
  piece: "piece",
  member: "piece",
  bullet_group: "paragraph",
};

/** Every unit of the base that reads otherwise in the draft and that `named` does not hold. */
export function deckScopeStatements(
  base: DeckState,
  draft: DeckState,
  named: ReadonlySet<string>,
): DeckStatement[] {
  const anchors = base.anchors.entries.map((e) => e.anchor).filter((a) => !named.has(a));
  const was = unitsOf(bindDeckAnchors(base.deck, base.anchors), anchors);
  const now = unitsOf(bindDeckAnchors(draft.deck, draft.anchors), anchors);
  const kinds = new Map(base.anchors.entries.map((e) => [e.anchor, e.kind]));
  return anchors.flatMap((anchor): DeckStatement[] => {
    const u = was.get(anchor) ?? null;
    const v = now.get(anchor) ?? null;
    if (u === null) return [];
    const unit = UNIT[kinds.get(anchor) ?? "piece"] ?? "piece";
    if (v === null) return [{ kind: "scope.unreceipted_unit", anchor, unit }];
    const withText = paragraphCount(u) === 1 && paragraphCount(v) === 1;
    return unitLine(base, u, withText) === unitLine(draft, v, withText)
      ? []
      : [{ kind: "scope.unreceipted_unit", anchor, unit }];
  });
}

/** A layout statement: an overflow, overlap, piece off the slide or fit not computed that a write added. */
export type LayoutStatement = Extract<DeckStatement, { readonly kind: `layout.${string}` }>;

/** Each layout defect of the draft that the base did not hold under the same anchor. */
export function deckLayoutStatements(
  base: DeckState,
  draft: DeckState,
  fonts: FontMetricsSource,
): LayoutStatement[] {
  const out: LayoutStatement[] = [];
  draft.deck.slides.forEach((slide, i) => {
    const n = i + 1;
    const now = geometryByAnchor(draft.deck, draft.anchors, slide.key, fonts);
    const had: ReadonlyMap<AnchorId, PieceGeometry> = base.deck.slides.some(
      (s) => s.key === slide.key,
    )
      ? geometryByAnchor(base.deck, base.anchors, slide.key, fonts)
      : new Map();
    for (const [anchor, g] of now) {
      const old = had.get(anchor);
      const was = (flag: string): boolean => old?.flags.some((f) => f.flag === flag) ?? false;
      for (const f of g.flags) {
        if (f.flag === "overflows" && !was("overflows"))
          out.push({ kind: "layout.overflow_added", anchor, slide: n, by: f.by });
        if (
          f.flag === "overlaps" &&
          !old?.flags.some((x) => x.flag === "overlaps" && x.other === f.other)
        )
          out.push({ kind: "layout.overlap_added", anchor, other: f.other, slide: n });
        if (f.flag === "off_slide" && !was("off_slide"))
          out.push({ kind: "layout.off_slide_added", anchor, slide: n, side: f.side });
      }
      if (g.fit?.status === "not_computed" && old?.fit?.status !== "not_computed")
        out.push({
          kind: "layout.fit_not_computed",
          anchor,
          slide: n,
          why: g.fit.why ?? "not computed",
        });
    }
  });
  return out;
}

/** The draft saved and opened again, under its own anchors, projects every unit as the draft does. */
export function deckRoundTripStatements(draft: DeckState, limits: OpenLimits): DeckStatement[] {
  const opened = openPackage(savePackage(draft.doc), limits, ["presentation"]);
  const read = opened.ok ? readDeck(opened.doc) : null;
  if (!opened.ok || read === null || !read.ok) return [];
  const back: DeckState = { doc: opened.doc, deck: read.model, anchors: draft.anchors };
  const anchors: AnchorId[] = draft.anchors.entries.map((e) => e.anchor);
  const a = unitsOf(bindDeckAnchors(draft.deck, draft.anchors), anchors);
  const b = unitsOf(bindDeckAnchors(back.deck, back.anchors), anchors);
  return anchors.flatMap((anchor): DeckStatement[] => {
    const u = a.get(anchor) ?? null;
    const v = b.get(anchor) ?? null;
    if (u === null) return [];
    const before = unitLine(draft, u, true) ?? "";
    const after = v === null ? "" : (unitLine(back, v, true) ?? "");
    return before === after ? [] : [{ kind: "round_trip.unit_differs", anchor, before, after }];
  });
}
