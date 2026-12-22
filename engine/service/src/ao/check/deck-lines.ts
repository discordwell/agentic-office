// What of a box, a table or notes that a deck has no more is gone: the lines of it that stand nowhere in the deck now.
// Slides merged into one keep every line in a box or in notes of another make. A line stands where it lost its bullet, a
// capital, a stop or its spacing, was joined with another, or was put in other words that keep most of its own.
import { titleText } from "../../core/deck-refs/app-props.ts";
import type { DeckModel, SlideModel } from "../../core/pml/index.ts";
import { bodyLines, slideLines, slideName } from "./deck-things.ts";
import type { Thing } from "./things.ts";

/** The share of a line's own words that another holds, from which on it is that line, worded anew. */
const KEPT = 0.6;
/** A line of fewer words of its own than this says too little to be missed alone. */
const TELLING = 2;
/** A table that lost this share of its cells is gone, though some of its words stand elsewhere. */
const TABLE_GONE = 0.6;

const wordsIn = (t: string): string[] => t.normalize("NFKC").toLowerCase().match(/[\p{L}\p{N}]+/gu) ?? [];
/** Scripts that part no words by spaces. */
const UNSPACED = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Thai}\p{Script=Lao}\p{Script=Khmer}\p{Script=Myanmar}]/u;
/** The words a line is known by: no figures, which an edit changes, and none of the small ones every line has. */
const ownWords = (t: string): Set<string> => new Set(wordsIn(t).filter((w) => /^\p{L}{4,}$/u.test(w) || UNSPACED.test(w)));

/** Whether a line's words stand in these lines as they are, in one or joined with others. */
function wholeIn(lines: readonly string[]): (line: string) => boolean {
  const all = ` ${lines.flatMap(wordsIn).join(" ")} `;
  const close = all.replaceAll(" ", "");
  return (line) => {
    const words = wordsIn(line);
    return words.length === 0 || all.includes(` ${words.join(" ")} `) || (UNSPACED.test(line) && close.includes(words.join("")));
  };
}

/** Whether a line stands in the deck, in any box, table or notes of it. */
function standsIn(deck: DeckModel): (line: string) => boolean {
  const lines = deck.slides.flatMap(slideLines);
  const whole = wholeIn(lines);
  const held = lines.map(ownWords);
  return (line) => {
    if (whole(line)) return true;
    const own = [...ownWords(line)];
    return own.length > 0 && held.some((h) => own.filter((w) => h.has(w)).length >= own.length * KEPT);
  };
}

const telling = (line: string): boolean => ownWords(line).size >= TELLING;
const OF_NOTES = "of the speaker notes";
const IN: Readonly<Partial<Record<Thing["kind"], string>>> = { "speaker notes": OF_NOTES, table: "of the table" };

/** What is gone of a thing the deck has no more: nothing where all its lines stand, the thing itself where none does, else each line that does not. */
export function goneOf(now: DeckModel): (t: Thing) => readonly Thing[] {
  const is = standsIn(now);
  return (t) => {
    const { lines, ...rest } = t;
    if (lines === undefined || lines.length === 0) return [t];
    const gone = lines.filter((l) => !is(l));
    if (gone.length === lines.length || (t.kind === "table" && gone.length >= lines.length * TABLE_GONE)) return [t];
    return gone.filter(telling).map((line) => ({ ...rest, kind: "line", same: line, words: line, place: IN[t.kind] ?? "" }));
  };
}

/** The share of a slide's lines that stand on one new slide, from which on it was put into that one, and the fewest. */
const MERGED = 0.6;
const LINES = 2;
/** Past this many of its lines gone, they were cut on purpose. */
const DROPPED = 3;

/** A slide's lines but its title's, which a slide put into another gives up. */
const ownLines = (s: SlideModel): string[] => {
  const title = new Set((titleText(s) ?? "").split("↵").map((l) => l.trim()));
  return slideLines(s).filter((l) => !title.has(l));
};

/** The lines that stand nowhere, of slides that are gone and whose other lines stand on one of the new. */
export function droppedInMerging(was: DeckModel, now: DeckModel, cut: ReadonlySet<SlideModel>): Thing[] {
  if (cut.size === 0) return [];
  const [is, held] = [standsIn(now), now.slides.map((s) => wholeIn(slideLines(s)))];
  return [...cut].flatMap((s) => {
    const lines = ownLines(s);
    if (lines.length < LINES || !held.some((has) => lines.filter(has).length >= lines.length * MERGED)) return [];
    const notes = new Set(bodyLines(s.notes?.body ?? null));
    const gone = lines.filter((l) => telling(l) && !is(l));
    if (gone.length > DROPPED) return [];
    return gone.map((line): Thing => ({ kind: "line", home: slideName(was, s), same: line, words: line, place: notes.has(line) ? OF_NOTES : "", beside: [] }));
  });
}
