// Where a slide lands in the order: right after the slide `after` names, or first. An add or duplicate that names the
// `after` an earlier add or duplicate of the phase named lands after that one, so such items land in their list order;
// a move lands right after its `after`. The landing gives the slides before and after it, which pick a new slide's
// master and every landing's section.
import type { AnchorId, SlideKey } from "@agentic-office/types";
import type { SlideChain } from "./chain.ts";

export interface Landing {
  /** The slide the landing follows in the order now, or null at the start. */
  readonly prev: SlideKey | null;
  readonly next: SlideKey | null;
  /** The landing's index in the order after it. */
  readonly at: number;
  readonly after: AnchorId | null;
}

/** Where slide `moving` (null: a new slide) lands after `after` (null: the start). */
export function landingAfter(
  chain: SlideChain,
  after: AnchorId | null,
  moving: AnchorId | null,
): Landing {
  const last = moving === null ? (chain.landed.get(after ?? "start") ?? after) : after;
  const order = chain.order.filter((a) => a !== moving);
  const i = last === null ? -1 : order.indexOf(last);
  const bound = chain.bound();
  const keyOf = (a: AnchorId | undefined): SlideKey | null =>
    a === undefined ? null : (bound.nodeOf(a)?.slide ?? null);
  return { prev: keyOf(order[i]), next: keyOf(order[i + 1]), at: i + 1, after };
}

/** The intended order once slide `anchor` has landed; a new slide is remembered for its `after`. */
export function landedAt(chain: SlideChain, anchor: AnchorId, l: Landing, isNew: boolean): void {
  const order = chain.order.filter((a) => a !== anchor);
  order.splice(l.at, 0, anchor);
  chain.order = order;
  if (isNew) chain.landed.set(l.after ?? "start", anchor);
}
