// Slides brought into a deck from another one. Their speaker notes may stand nowhere in it: a program that draws a slide
// anew in the look of the deck copies what the slide shows, and its notes are seen by nobody until the talk. And their
// pictures may stand in one another's places: a frame names its picture by a number (r:embed), and one that copies the
// frames and puts the pictures in anew, in another order, gives the numbers to others.
import type { PieceModel, SlideModel } from "../../core/pml/index.ts";
import { bodyWords, every, slideName, slideWords, type DeckRead } from "./deck-things.ts";
import { mediaSign } from "./media.ts";
import { slidesNow } from "./slide-pairs.ts";
import { cut, listed, thingsSaid, type Finding, type Thing } from "./things.ts";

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

/** A slide's frames of pictures by their names and places, but for those that two share, each with what it shows. */
function framesOf({ doc }: DeckRead, s: SlideModel): Map<string, { readonly p: PieceModel; readonly shows: string }> {
  const frames = every(s.pieces).flatMap((p) => {
    const shows = p.kind === "picture" ? mediaSign(doc, p.picture?.media ?? null) : "";
    return shows === "" ? [] : [{ p, shows }];
  });
  const at = Map.groupBy(frames, ({ p: { name, box: b } }) => [name, b.x, b.y, b.w, b.h].join(" "));
  return new Map([...at].flatMap(([k, [f, ...more]]) => (f === undefined || more.length > 0 ? [] : [[k, f]])));
}

/** The same of frames that stand where they stood on the other deck's slide and show another of its pictures. `others`: the
 *  decks that `now` was made from but for that one, whose slides are theirs. */
export function picturesCrossed(from: DeckRead, now: DeckRead, others: readonly DeckRead[], name: string): Finding[] {
  const mine = new Set(others.flatMap((o) => [...slidesNow(o, now).to].flatMap(([a, b]) => (standsOn(a, b) ? [b] : []))));
  return [...slidesNow(from, now).to].flatMap(([a, b]): Finding[] => {
    if (mine.has(b) || !standsOn(a, b)) return [];
    const [were, are] = [framesOf(from, a), framesOf(now, b)];
    const theirs = new Set([...were.values()].map((f) => f.shows));
    const turned = [...were].flatMap(([k, f]) => {
      const shows = are.get(k)?.shows ?? f.shows;
      return shows !== f.shows && theirs.has(shows) ? [`"${cut(f.p.name, 40)}"`] : [];
    });
    if (turned.length === 0) return [];
    const one = turned.length === 1;
    return [
      {
        key: `crossed pictures ${slideName(now.deck, b)}`,
        at: slideName(now.deck, b),
        seen: `the ${one ? "picture" : "pictures"} ${listed(turned)} ${one ? "shows" : "show"} another of the slide's pictures than in "${name}", as the ${one ? "number its frame names it" : "numbers their frames name them"} by (r:embed) ${one ? "means" : "mean"} another here`,
        fix: "Put into each frame the number that its own picture was given in this deck",
        rank: 0,
      },
    ];
  });
}
