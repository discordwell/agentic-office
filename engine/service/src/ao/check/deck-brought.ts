// Slides brought into a deck from another one, whose speaker notes stand nowhere in it: a program that draws a slide
// anew in the look of the deck copies what the slide shows, and its notes are seen by nobody until the talk.
import type { SlideModel } from "../../core/pml/index.ts";
import { bodyWords, slideName, slideWords, type DeckRead } from "./deck-things.ts";
import { slidesNow } from "./slide-pairs.ts";
import { thingsSaid, type Finding, type Thing } from "./things.ts";

/** The share of a slide's words that stand on the one that was made from it. */
const MOST = 0.6;
/** Notes of fewer words are told of nothing. */
const FEWEST = 4;

const wordsIn = (text: string): string[] => text.toLowerCase().match(/[\p{L}\p{N}]+/gu) ?? [];
const notesOf = (s: SlideModel): string => bodyWords(s.notes?.body ?? null);

function standsOn(from: SlideModel, to: SlideModel): boolean {
  const [words, there] = [new Set(wordsIn(slideWords(from))), new Set(wordsIn(slideWords(to)))];
  return words.size > 0 && [...words].filter((w) => there.has(w)).length >= words.size * MOST;
}

/**
 * `from`: another deck, some of whose slides stand in `now`, called `name`; `own`: the deck that `now` was made from. A
 * slide with notes of its own now was given others, and a deck without any notes has no use for them.
 */
export function notesLeft(from: DeckRead, now: DeckRead, own: DeckRead, name: string): Finding[] {
  const here = now.deck.slides.map(notesOf).join("\n");
  if (here.trim() === "") return [];
  const mine = new Set(slidesNow(own, now).to.values());
  const things = [...slidesNow(from, now).to].flatMap(([a, b]): Thing[] => {
    const words = notesOf(a);
    if (mine.has(b) || notesOf(b) !== "" || wordsIn(words).length < FEWEST || here.includes(words) || !standsOn(a, b)) return [];
    return [{ kind: "speaker notes", home: name, same: words, words, place: `on ${slideName(now.deck, b)}`, beside: [] }];
  });
  if (things.length === 0) return [];
  const one = things.length === 1;
  return [
    {
      key: `notes left ${things.map((t) => t.same).join("|")}`,
      at: `the slides from "${name}"`,
      seen: `${thingsSaid("speaker notes", things)} stand nowhere in this deck`,
      fix: `Put ${one ? "them" : "each"} into the notes of ${one ? "that slide" : "its slide"}, or say in your reply that they were left out`,
      rank: 1,
    },
  ];
}
