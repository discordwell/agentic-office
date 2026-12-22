// deck.read: one DeckProjection per draft and arm, rendered by the deck-view renderers. A read prints the header, one
// line per slide, then whole slides until the budget, never half a slide, and names the call that reads the rest.
// `slides` picks slides by number, range or anchor; `layouts` lists every layout; `flagged` lists only the pieces with
// a ⚑; `usesLayout` lists the slides on one layout. The builder renders the value to size it, so the arm's own text
// decides how many slides fit. A first slide past the budget alone prints whole: no call reads part of a slide, so the
// renderer's backstop must never cut it.
import type { DeckProjection, DeckReadInput, SlideView } from "@agentic-office/contracts";
import { renderDeckProjection } from "@agentic-office/contracts/deck-view";
import { deckFrame } from "./frame.ts";
import { pickSlides, slidesText, type DeckReadRefusal } from "./select.ts";
import type { DeckState, DeckViewContext } from "./state.ts";
import { slideView } from "./views.ts";

export type DeckReadResult =
  | { readonly ok: true; readonly projection: DeckProjection; readonly text: string }
  | { readonly ok: false; readonly reason: DeckReadRefusal };

type PieceView = SlideView["pieces"][number];
const flagged = (p: PieceView): boolean =>
  p.flags.length > 0 ||
  p.units.some((u) => u.paragraphs.some((x) => x.flags.length > 0)) ||
  p.children.some(flagged);

/** A slide cut to the pieces that hold a ⚑, for `flagged`. */
function flaggedOnly(v: SlideView): SlideView {
  return {
    ...v,
    pieces: v.pieces.filter(flagged),
    notes: { ...v.notes, paragraphs: v.notes.paragraphs.filter((x) => x.flags.length > 0) },
  };
}

export function readDeckView(
  state: DeckState,
  input: DeckReadInput,
  ctx: DeckViewContext,
): DeckReadResult {
  const deck = state.deck;
  const frame = deckFrame(state, ctx, { allLayouts: input.layouts === true });
  const picked = pickSlides(deck, frame.env.bound, input);
  if (!picked.ok) return picked;
  const lines = frame.lines.filter((_, i) => picked.lines.includes(i));
  const wanted =
    input.flagged === true
      ? picked.slides.filter((i) => (frame.lines[i]?.flags ?? 0) > 0)
      : picked.slides;
  const value = (shown: readonly SlideView[]): DeckProjection => {
    const rest = wanted.slice(shown.length);
    return {
      header: frame.header,
      lines,
      slides: shown,
      footer: {
        complete: rest.length === 0,
        shown: shown.length,
        of: wanted.length,
        next:
          rest.length === 0
            ? null
            : {
                slides: slidesText(rest.map((i) => i + 1)),
                ...(input.flagged === true ? { flagged: true as const } : {}),
              },
      },
    };
  };
  const render = (v: DeckProjection): string =>
    renderDeckProjection(v, ctx.switches, Number.MAX_SAFE_INTEGER, ctx.render);
  const views: SlideView[] = [];
  const bounded = Number.isFinite(ctx.budgetChars);
  for (const i of wanted) {
    const slide = deck.slides[i];
    if (slide === undefined) continue;
    const v = slideView(frame.env, slide, i + 1, frame.geometry(i));
    const next = [...views, input.flagged === true ? flaggedOnly(v) : v];
    if (bounded && views.length > 0 && render(value(next)).length > ctx.budgetChars) break;
    views.push(...next.slice(views.length));
  }
  const projection = value(views);
  return { ok: true, projection, text: render(projection) };
}
