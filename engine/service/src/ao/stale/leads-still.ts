// Whether a reference still leads its reader right though what it named is gone or stands under another number: "Take a
// pencil (slide 4)" does where another slide is the fourth now and asks for a pencil, and "clause 7" where the clause
// that has the number now is the one of before under a new heading.
import { stem, tells } from "./figures.ts";
import { sentenceAt, type Place } from "./places.ts";

/** The words that say what a text is about, each by its beginning. */
const wordsIn = (text: string): string[] => (text.match(/\p{L}+/gu) ?? []).filter(tells).map(stem);

/** Whether two texts have a word in common that says what they are about. */
export const shareAWord = (a: string, b: string): boolean => {
  const own = new Set(wordsIn(a));
  return wordsIn(b).some((w) => own.has(w));
};

/** A place with all that stands under it: a slide's, a heading's as far as the next as deep or less; of any other, itself. */
function partOf(places: readonly Place[], from: number): readonly Place[] {
  const of = places[from];
  if (of === undefined) return [];
  const ends = (p: Place): boolean => (of.slide === undefined ? p.level !== undefined && p.level <= (of.level ?? 0) : p.slide !== undefined);
  if (of.kind !== "head") return [of];
  const n = places.findIndex((p, k) => k > from && ends(p));
  return places.slice(from, n < 0 ? undefined : n);
}

/** What stands under one number, and how many of its places have each word. */
export interface Part {
  readonly places: readonly Place[];
  readonly words: ReadonlyMap<string, number>;
}
/** The parts of a file that have a number of one kind, each by the id of the place that has it. */
export type Parts = ReadonlyMap<string, Part>;

export const partsBy = (places: readonly Place[], numberOf: (p: Place) => string | null): Parts =>
  new Map(
    places.flatMap((p, k) => {
      if (numberOf(p) === null) return [];
      const own = partOf(places, k);
      const words = Map.groupBy(own.flatMap((x) => [...new Set(wordsIn(x.text))]), (w) => w);
      return [[p.id, { places: own, words: new Map([...words].map(([w, all]) => [w, all.length] as const)) }] as const];
    }),
  );

/** Whether a word of `citing` stands in the part in another place too. */
const holder = (citing: Place) => (part: Part, word: string): boolean => (part.words.get(word) ?? 0) > (part.places.some((p) => p.id === citing.id) ? 1 : 0);

/** Whether half of what stood under the one number and is not its heading stands under the other. */
function sameUnder(was: Part, here: Part): boolean {
  const [rest, ids] = [was.places.slice(1), new Set(here.places.map((p) => p.id))];
  return rest.length > 0 && rest.filter((p) => ids.has(p.id)).length * 2 >= rest.length;
}

/**
 * What tells that the reference `text` at `at` of `citing` leads right still: "the same", what it named under a new
 * heading; or "words", as what has its number now is new and has more of the sentence's words than what it named, which
 * another reference beside it that leads wrong for certain belies; null where nothing does. `was`: what it named;
 * `here`: what has its number now, `isNew` where it was not there before: a neighbour that only moved up was there to
 * be named and was not; `there`: what it named as it stands now, undefined where it is gone. A word that most of the
 * file's `parts` have tells nothing.
 */
export function leadsStill(
  { citing, at, text }: { readonly citing: Place; readonly at: number; readonly text: string },
  { was, here, isNew, there, parts }: { readonly was: Part; readonly here: Part; readonly isNew: boolean; readonly there: Part | undefined; readonly parts: Parts },
): "the same" | "words" | null {
  if (there === undefined && sameUnder(was, here)) return "the same";
  if (!isNew) return null;
  const holds = holder(citing);
  const [own, most] = [new Set(wordsIn(text)), Math.max(1, parts.size / 2)];
  const cited = [...new Set(wordsIn(sentenceAt(citing.text, at)))].filter((w) => !own.has(w) && [...parts.values()].filter((p) => holds(p, w)).length <= most);
  const held = (part: Part | undefined): number => (part === undefined ? 0 : cited.filter((w) => holds(part, w)).length);
  return held(here) > held(there) ? "words" : null;
}
