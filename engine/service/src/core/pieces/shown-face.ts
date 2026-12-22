// The face a deck's slides show their words in where that is not the theme's body face: people set another font on
// every slide and leave the theme's as it was. A new piece that names no face draws in the theme's, which no slide of
// such a deck shows, so it states this one. A slide's vote is the face most of its characters outside its title are
// drawn in; the words of ao's own composed pieces have none. With classes off, or three slides that agree on none, the
// theme's face stands.
import type { DeckModel, PieceModel } from "../pml/index.ts";
import { textClasses } from "./classes.ts";
import { COMPOSED } from "./dense.ts";
import { hasText, paragraphText, type Member } from "./members.ts";
import { HABIT_MIN_SLIDES, HABIT_SHARE } from "./thresholds.ts";

const caches = new WeakMap<DeckModel, Map<string, string | null>>();
const TITLES: ReadonlySet<string> = new Set(["title", "cover.title", "notes"]);

/** Whether the member's words are in a piece ao composed, whose face is the one this gives. */
const composed = (m: Member): boolean => {
  const top: PieceModel | undefined = m.slide.pieces[m.path[0] ?? -1];
  return m.path.length > 1 && top?.kind === "group" && COMPOSED.has(top.name);
};

/** The key with the most in `of`, and how much. */
const most = (of: ReadonlyMap<string, number>): readonly [string, number] | undefined =>
  [...of].sort((a, b) => b[1] - a[1])[0];

function faceOn(deck: DeckModel, master: string): string | null {
  const { members, looks } = textClasses(deck);
  const slides = new Map<number, Map<string, number>>();
  for (const m of members) {
    const face = looks.get(m)?.face;
    if (m.master.part !== master || face === undefined || TITLES.has(m.role) || !hasText(m.para) || composed(m)) continue;
    const of = slides.get(m.slideIndex) ?? new Map<string, number>();
    slides.set(m.slideIndex, of.set(face, (of.get(face) ?? 0) + paragraphText(m.para).length));
  }
  const votes = new Map<string, number>();
  for (const of of slides.values()) {
    const face = most(of)?.[0];
    if (face !== undefined) votes.set(face, (votes.get(face) ?? 0) + 1);
  }
  const best = most(votes);
  const themes = deck.masters.find((m) => m.part === master)?.theme.fonts.minor.latin ?? null;
  return best === undefined ||
    slides.size < HABIT_MIN_SLIDES ||
    best[1] < HABIT_SHARE * slides.size ||
    best[0].toLowerCase() === themes?.toLowerCase()
    ? null
    : best[0];
}

/** The face new words on a slide of this master (its part) state, null where the theme's body face is the deck's. */
export function shownFace(deck: DeckModel, master: string): string | null {
  const cache = caches.get(deck) ?? new Map<string, string | null>();
  caches.set(deck, cache);
  const hit = cache.get(master);
  if (hit !== undefined) return hit;
  const face = faceOn(deck, master);
  cache.set(master, face);
  return face;
}
