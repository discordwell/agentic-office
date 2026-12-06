// The unknown_ext holder: a slide-level p:extLst block whose URI is not in core/pml's known table may name the slide's
// shapes in a way no holder reads, so a piece delete on that slide refuses with would_break_links, kind
// unknown_extension. Paragraph edits keep it: an extension names shapes, not their text.
import {
  inSlide,
  NOTHING,
  type DeckReferenceHolder,
  type HolderContext,
  type HolderResult,
  type SlideChange,
} from "./holders.ts";

function rewrite(ctx: HolderContext, change: SlideChange): HolderResult {
  if (change.deleted.length === 0 || change.slide.ext.every((e) => e.known)) return NOTHING;
  const slide = ctx.bound.anchorOf(change.slide.key, "slide", []);
  if (slide === null) return NOTHING;
  const number = ctx.bound.deck.slides.findIndex((s) => s.key === change.slide.key) + 1;
  return {
    ok: false,
    reason: {
      code: "would_break_links",
      slide,
      links: change.deleted.map((d) => ({
        from: d.anchor,
        slide: number,
        kind: "unknown_extension" as const,
      })),
    },
  };
}

export const UNKNOWN_EXT: DeckReferenceHolder = inSlide(
  "unknown_ext",
  ["piece_deleted", "paragraphs"],
  rewrite,
);
