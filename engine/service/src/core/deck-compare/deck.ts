// Two decks compared: which slide is which, what differs in each, and what they stand on. The comparison always runs
// from the one deck to the other, whichever of them is the older, so that both ways round it finds the same.
import type { PartName, SlideKey } from "@agentic-office/types";
import { authorsOf } from "./comments.ts";
import { Ctx, SideCtx, type PropDiff } from "./ctx.ts";
import { compareGrounds, deckProperties, isRewritten, layoutNames, pairGrounds, type GroundDiff, type GroundPairs } from "./ground.ts";
import type { DeckSide } from "./side.ts";
import type { News } from "./news.ts";
import { compareSlides, pairSlides, type SlideDiff } from "./slides.ts";
import { outOfOrder } from "./text.ts";

export interface DeckDiff {
  readonly ctx: Ctx;
  readonly slidePairs: ReadonlyMap<number, number>;
  readonly slides: readonly SlideDiff[];
  readonly gone: readonly number[];
  readonly added: readonly number[];
  readonly grounds: GroundPairs;
  readonly standing: readonly GroundDiff[];
  readonly props: readonly PropDiff[];
}

/**
 * `news`: what another version of `x` put in, which is no slide, box or line of `x` in `y`. `known`: slides of `x` by those
 * of `y` they are, by their ids, where a join knows it.
 */
export function compareDecks(x: DeckSide, y: DeckSide, news: News | null = null, known?: ReadonlyMap<SlideKey, SlideKey>): DeckDiff {
  const [a, b] = [new SideCtx(x), new SideCtx(y)];
  const rewritten = isRewritten(a, b);
  const slidePairs = pairSlides(a, b, rewritten, news, known);
  const [names, namesB] = [new Map<PartName, string>(), new Map<PartName, string>()];
  x.deck.slides.forEach((s, k) => names.set(s.part, `slide ${k + 1}`));
  for (const [i, j] of slidePairs) namesB.set(y.deck.slides[j]?.part ?? ("" as PartName), `slide ${i + 1}`);
  y.deck.slides.forEach((s, k) => namesB.has(s.part) || namesB.set(s.part, `a new slide ${k + 1}`));
  a.slideName = names;
  b.slideName = namesB;
  const ctx = new Ctx(a, b, rewritten, news);
  const grounds = pairGrounds(ctx);
  const beside = { layouts: layoutNames(ctx, grounds), authors: [authorsOf(a), authorsOf(b)] as const };
  const moved = outOfOrder([...slidePairs]);
  const taken = new Set(slidePairs.values());
  const slides = [...slidePairs].sort((p, q) => p[0] - q[0]).flatMap(([i, j]) => compareSlides(ctx, i, j, moved.has(i), beside) ?? []);
  const standing = compareGrounds(ctx, grounds);
  const gone = x.deck.slides.map((_, k) => k).filter((k) => !slidePairs.has(k));
  const added = y.deck.slides.map((_, k) => k).filter((k) => !taken.has(k));
  const props = ctx.differing("deck", deckProperties(a, new Set([...gone, ...moved])), deckProperties(b, new Set([...added, ...[...moved].flatMap((i) => slidePairs.get(i) ?? [])])));
  ctx.isDone = true;
  return {
    ctx,
    slidePairs,
    slides,
    gone,
    added,
    grounds,
    standing,
    props,
  };
}
