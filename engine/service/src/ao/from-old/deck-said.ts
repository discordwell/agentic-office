// What the receipt says of an old deck and the one made from it: each slide's words and notes held against the same
// slide's, and tables, pictures, objects and comments counted in both.
import type { DeckSlide, DeckStands, DeckThing } from "./deck-types.ts";
import { countLine, leftSaid, plural, wordsLine, type Compared } from "./said.ts";

const THINGS: readonly (readonly [DeckThing, string])[] = [
  ["tables", "table"],
  ["pictures", "picture"],
  ["objects", "embedded object"],
  ["comments", "comment"],
];

const wordsOf = (slides: readonly DeckSlide[], kind: "words" | "notes"): string[] => slides.flatMap((s) => [...s[kind]]);

/** The words that differ, slide by slide, or over the whole deck where it has more or fewer slides now. */
function wordLines(was: DeckStands, now: DeckStands, kind: "words" | "notes"): string[] {
  const what = kind === "words" ? "" : "the notes of ";
  if (was.slides.length !== now.slides.length) return wordsLine(`${what}its slides`, wordsOf(was.slides, kind), wordsOf(now.slides, kind));
  return was.slides.flatMap((s, k) => wordsLine(`${what}slide ${k + 1}`, s[kind], now.slides[k]?.[kind] ?? []));
}

/** The slides, and those the show passes over where they are not the same. */
function slideLines(was: DeckStands, now: DeckStands): string[] {
  const count = countLine("slide", was.slides.length, now.slides.length);
  if (count.length > 0) return count;
  return was.slides.flatMap((s, k) =>
    s.hidden === now.slides[k]?.hidden ? [] : [`slide ${k + 1} is ${s.hidden ? "hidden in the old file and shown" : "shown in the old file and hidden"} now`],
  );
}

export function deckCompared(was: DeckStands, now: DeckStands): Compared {
  const [slides, words, notes] = [slideLines(was, now), wordLines(was, now, "words"), wordLines(was, now, "notes")];
  const [footers, comments] = [wordsLine("its footers", was.footers, now.footers), wordsLine("its comments", was.comments, now.comments)];
  const hidden = was.slides.filter((s) => s.hidden).length;
  const [shown, noted] = [wordsOf(was.slides, "words").length, wordsOf(was.slides, "notes").length];
  return {
    same: [
      ...(slides.length === 0 ? [`${plural(was.slides.length, "slide")}${hidden === 0 ? "" : ` (${hidden} hidden)`}`] : []),
      ...(words.length === 0 && shown > 0 ? [`${plural(shown, "word")} on them`] : []),
      ...(notes.length === 0 && noted > 0 ? [`${plural(noted, "word")} of notes`] : []),
      ...(footers.length === 0 && was.footers.length > 0 ? ["the footer"] : []),
      ...THINGS.flatMap(([k, what]) => (was.things[k] > 0 && was.things[k] === now.things[k] ? [plural(was.things[k], what)] : [])),
    ],
    apart: [...slides, ...words, ...notes, ...footers, ...THINGS.flatMap(([k, what]) => countLine(what, was.things[k], now.things[k])), ...comments],
    left: leftSaid(was, now.linked),
    unseen: "where things stand on a slide, fonts, colours, animations, transitions, the master slides, where links lead, what a chart draws, and slide numbers and dates",
  };
}
