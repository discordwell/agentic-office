// A deck whose slides were made narrower and whose titles and texts were made narrower with them more than once: a
// script that multiplies the width of each shape on the master, the layouts and the slides alike takes for a slide's
// own what a place has from its layout. The titles break and the text fills a part of each slide.
import { every, listed, slidesNow, type Finding } from "@agentic-office/service/ao/check";
import type { PieceModel, SlideModel } from "@agentic-office/service/core/pml";
import { hasText } from "@agentic-office/service/core/fit";
import type { DeckLook } from "./parts.ts";

/** The least share of the slide a place took for its own to be missed, and how near a factor comes to be taken for one. */
const WIDE = 0.5;
const NEAR = 0.03;
/** From so many slides on it is the way they were made, and no slide's own layout. */
const SLIDES = 2;
const NAMED = 4;
const FOOT: ReadonlySet<string> = new Set(["dt", "ftr", "sldNum"]);
const IN = 914_400;

const placeOf = (p: PieceModel): string | null =>
  p.placeholder === null || FOOT.has(p.placeholder.type) || !hasText(p.text) ? null : `${p.placeholder.type} ${String(p.placeholder.idx)}`;

interface Narrowed {
  readonly slide: number;
  readonly title: boolean;
  /** Its share of the slide's width before and now. */
  readonly was: number;
  readonly now: number;
}

export function scaledTwice({ was, now }: DeckLook): Finding[] {
  if (was === null) return [];
  const [from, to] = [was.deck.size.cx, now.deck.size.cx];
  const by = to / from;
  if (by > 0.95) return [];
  const numbers = new Map(now.deck.slides.map((s, k) => [s, k + 1] as const));
  const again = (share: number): boolean => [by, by ** 2].some((k) => Math.abs(share - k) <= NEAR);
  const on = (a: SlideModel, b: SlideModel): Narrowed[] => {
    const olds = new Map(every(a.pieces).flatMap((p) => (placeOf(p) === null ? [] : [[placeOf(p), p] as const])));
    return every(b.pieces).flatMap((p) => {
      const old = olds.get(placeOf(p));
      if (old === undefined) return [];
      const [before, after] = [old.box.w / from, p.box.w / to];
      return before >= WIDE && again(after / before) ? [{ slide: numbers.get(b) ?? 0, title: /title/iu.test(p.placeholder?.type ?? ""), was: before, now: after }] : [];
    });
  };
  const all = [...slidesNow(was, now).to].flatMap(([a, b]) => on(a, b));
  const slides = [...new Set(all.map((n) => n.slide))].toSorted((a, b) => a - b);
  const [first] = all;
  if (first === undefined || slides.length < SLIDES) return [];
  const percent = (share: number): string => `${Math.round(100 * share)}%`;
  const which = slides.length > NAMED ? `${slides.length} of the ${now.deck.slides.length} slides` : `slides ${listed(slides.map(String))}`;
  const inches = (emu: number): string => String(Number((emu / IN).toFixed(2)));
  return [
    {
      key: "places scaled twice",
      at: "the slides",
      seen: `on ${which} the ${first.title ? "title" : "text"} takes ${percent(first.now)} of the slide's width, where it took ${percent(first.was)}: the slides went from ${inches(from)} in wide to ${inches(to)} in, and these places were narrowed for that more than once`,
      fix: `Multiply each left edge and width of the old deck by ${by.toFixed(3)} once: on the master, on the layouts, and on a slide where the place has its own there (a:xfrm)`,
      rank: 1,
    },
  ];
}
