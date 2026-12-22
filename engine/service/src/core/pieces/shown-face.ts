// The faces a deck's slides show their words in where those are not the theme's: people set another font on every slide
// and leave the theme's as it was. A new piece that names no face draws in the theme's, which no slide of such a deck
// shows, so it states these: one for its words, and one for the East Asian letters among them, which a run names apart.
// A slide's vote is the face most of its letters are drawn in, its title's apart from the rest; the words of ao's own
// composed pieces have none. With classes off, or three slides that agree on none, the theme's face stands.
import { lettersIn } from "@agentic-office/contracts/marks";
import type { DeckModel, PieceModel } from "../pml/index.ts";
import { textClasses } from "./classes.ts";
import { COMPOSED } from "./dense.ts";
import { hasText, paragraphText, type Member } from "./members.ts";
import { HABIT_MIN_SLIDES, HABIT_SHARE } from "./thresholds.ts";

/** Which of a slide's words are asked: its title's, or the others. */
type Words = "title" | "text";
/** How many letters of a member stand in each face; null: in the theme's. */
type Letters = (m: Member) => readonly (readonly [face: string | null, letters: number])[];

const caches = new WeakMap<DeckModel, Map<string, string | null>>();
const TITLES: ReadonlySet<string> = new Set(["title", "cover.title"]);

/** Whether the member's words are in a piece ao composed, whose face is the one this gives. */
const composed = (m: Member): boolean => {
  const top: PieceModel | undefined = m.slide.pieces[m.path[0] ?? -1];
  return m.path.length > 1 && top?.kind === "group" && COMPOSED.has(top.name);
};

const asked = (m: Member, master: string, words: Words): boolean =>
  m.master.part === master &&
  m.role !== "notes" &&
  TITLES.has(m.role) === (words === "title") &&
  hasText(m.para) &&
  !composed(m);

/** The key with the most in `of`, and how much. */
const most = <K>(of: ReadonlyMap<K, number>): readonly [K, number] | undefined =>
  [...of].sort((a, b) => b[1] - a[1])[0];

const add = <K>(of: Map<K, number>, key: K, n: number): Map<K, number> => of.set(key, (of.get(key) ?? 0) + n);

/** The face most slides of the master show in the words asked, by the letters `of` counts; null where most agree on none. */
function agreed(deck: DeckModel, master: string, words: Words, of: Letters): string | null {
  const slides = new Map<number, Map<string | null, number>>();
  for (const m of textClasses(deck).members) {
    if (!asked(m, master, words)) continue;
    for (const [face, letters] of of(m))
      slides.set(m.slideIndex, add(slides.get(m.slideIndex) ?? new Map<string | null, number>(), face, letters));
  }
  const votes = new Map<string | null, number>();
  for (const slide of slides.values()) {
    const won = most(slide);
    if (won !== undefined) add(votes, won[0], 1);
  }
  const best = most(votes);
  return best === undefined || slides.size < HABIT_MIN_SLIDES || best[1] < HABIT_SHARE * slides.size ? null : best[0];
}

function kept(deck: DeckModel, key: string, find: () => string | null): string | null {
  const cache = caches.get(deck) ?? new Map<string, string | null>();
  caches.set(deck, cache);
  const hit = cache.get(key);
  if (hit !== undefined) return hit;
  const face = find();
  cache.set(key, face);
  return face;
}

/** The face new words on a slide of this master (its part) state, null where the theme's body face is the deck's. */
export const shownFace = (deck: DeckModel, master: string): string | null =>
  kept(deck, master, () => {
    const { looks } = textClasses(deck);
    const best = agreed(deck, master, "text", (m) => {
      const face = looks.get(m)?.face;
      return face === undefined ? [] : [[face, paragraphText(m.para).length]];
    });
    const themes = deck.masters.find((m) => m.part === master)?.theme.fonts.minor.latin ?? null;
    return best?.toLowerCase() === themes?.toLowerCase() ? null : best;
  });

const easternLetters: Letters = (m) =>
  m.para.runs.flatMap((r) => {
    if (r.kind !== "text") return [];
    const letters = lettersIn(r.text, "eastAsia");
    const { ea } = r.props;
    return letters === 0 ? [] : [[ea !== undefined && "name" in ea ? ea.name : null, letters] as const];
  });

/**
 * The face East Asian letters new to a slide of this master (its part) state, in a title or in other words: the one the
 * slides' runs name for theirs; null where most name none.
 */
export const shownEastAsian = (deck: DeckModel, master: string, words: Words): string | null =>
  kept(deck, `${words} ${master}`, () => agreed(deck, master, words, easternLetters));
