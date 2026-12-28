// The figures, dates and names that a change left as they were in a deck, though its slides say others now: in another
// slide's words or notes, beside a table or a chart, in an agenda. They are read from the deck as its folder is laid out.
import { deckPlaces, pairedPlaces, shareAWord, untrueIn, wrongInNew, type FileNames, type Place } from "@agentic-office/service/ao";
import { slidesNow, slideWords, untrueFindings, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import { parseSlide } from "@agentic-office/service/ao/deck";
import { chartAlts, chartTold, notSummed, offTotalsInDeck } from "@agentic-office/service/ao/found";
import { knownOf, type DeckBase } from "../folder.ts";

export const deckPlacesOf = (b: DeckBase): Place[] =>
  deckPlaces(
    b.slides.map((s) => ({ file: s.file, doc: parseSlide(b.files[s.file] ?? "", knownOf(b), b.layouts) })),
    b.files["deck.md"] ?? "",
  );

export interface DeckPair {
  /** Both as their folders are laid out, and as their files read; `was` null where no old one is known. */
  readonly laid: { readonly was: DeckBase | null; readonly now: DeckBase };
  readonly read: { readonly was: DeckRead | null; readonly now: DeckRead };
  /** "2027-03-02", as sentences say what is past. */
  readonly today: string;
  readonly names?: FileNames | undefined;
}

/** Slides as a person counts them, for the folder's files that a text names by their lines; rows of one slide, which only their lines told apart, by their place. */
const bySlide = (text: string): string =>
  text
    .replace(/slides\/0*(\d+)-\w+\.md(?: lines? \d+)?/gu, "slide $1")
    .replace(/deck\.md(?: lines? \d+)?/gu, "the deck")
    .replace(/the rows from (slide \d+) to \1(?!\d)/gu, "the rows above it");

/** The number each slide had, with the one it has now, of those that say something still of what they said. */
const numbersNow = (was: DeckRead, now: DeckRead): ReadonlyMap<number, number> =>
  new Map(
    [...slidesNow(was, now).to].flatMap(([a, b]) => {
      const [old, is] = [slideWords(a), slideWords(b)];
      return old === is || shareAWord(old, is) ? [[was.deck.slides.indexOf(a) + 1, now.deck.slides.indexOf(b) + 1] as const] : [];
    }),
  );

/** What deck.md gives of the whole deck, as a person finds it. */
const ofDeck = (p: Place): Place => (p.at.startsWith("deck.md") ? { ...p, at: p.kind === "running" ? "the slides' footer" : "the title in the file's properties" } : p);

const leftUntrue = ({ was, now }: DeckPair["laid"], slides: ReadonlyMap<number, number> | undefined, today: string, names: FileNames | undefined): Finding[] => {
  const before = was === null ? [] : deckPlacesOf(was);
  // A deck with no old one: its sums and measures. The words that stand in it for others are the look of standIns.
  const untrue = was === null ? wrongInNew(deckPlacesOf(now)) : untrueIn({ before, after: pairedPlaces(before, deckPlacesOf(now), slides).map(ofDeck), names }, () => [], today);
  return untrueFindings(untrue).map((f) => ({ ...f, at: bySlide(f.at), seen: bySlide(f.seen), fix: bySlide(f.fix) }));
};

/** Whether a finding is on no chart's alt text of which one of `told` names every value it no longer draws. */
const notOf = (told: readonly Finding[]) => ({ at }: Finding): boolean => {
  const slide = /^a chart's alt text \((slide \d+)\)/u.exec(at)?.[1];
  return slide === undefined || !told.some((t) => t.at.startsWith(`${slide},`));
};

/** Whether no line on what a slide's chart draws names the figure already. */
const notDrawn = (told: readonly Finding[]) => ({ key, at, seen }: Finding): boolean => {
  const [slide, shows] = [/\bslide \d+\b/u.exec(at)?.[0], /^"([^"]*)"/u.exec(seen)?.[1]];
  return !key.startsWith("untrue cited ") || !told.some((t) => t.at.startsWith(`${slide} (`) && t.seen.includes(`"${shows}"`));
};

export const deckUntrue = ({ laid, read: { was, now }, today, names }: DeckPair): Finding[] =>
  leftUntrue(laid, was === null ? undefined : numbersNow(was, now), today, names)
    .filter(notOf(chartAlts({ was, now }).filter((f) => f.seen.includes("still gives"))))
    .filter(notDrawn(chartTold({ was, now })))
    .filter(notSummed(offTotalsInDeck({ was, now })));
