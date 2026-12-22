// What of a box, a table or notes that a deck has no more is gone: the lines of it that stand nowhere in the deck now.
// Slides merged into one keep every line in a box or in notes of another make. A line stands where it lost its bullet, a
// capital, a stop or its spacing, was joined with another, or was changed in a word or two.
import { bagOf, similarity } from "../../core/compare/align.ts";
import { titleText } from "../../core/deck-refs/app-props.ts";
import type { DeckModel, SlideModel } from "../../core/pml/index.ts";
import { bodyLines, slideLines, slideName } from "./deck-things.ts";
import type { Thing } from "./things.ts";

/** How like a line of this many words or more is to another for it to be that one changed; more where the other stood in the old deck beside it. */
const LIKE = 0.7;
const TWIN = 0.9;
const WORDS = 4;

const wordsIn = (t: string): string[] => t.normalize("NFKC").toLowerCase().match(/[\p{L}\p{N}]+/gu) ?? [];
/** Scripts that part no words by spaces. */
const UNSPACED = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Thai}\p{Script=Lao}\p{Script=Khmer}\p{Script=Myanmar}]/u;

/** Whether a line's words stand in these lines as they are, in one or joined with others. */
function wholeIn(lines: readonly string[]): (line: string) => boolean {
  const all = ` ${lines.flatMap(wordsIn).join(" ")} `;
  const close = all.replaceAll(" ", "");
  return (line) => {
    const words = wordsIn(line);
    return words.length === 0 || all.includes(` ${words.join(" ")} `) || (UNSPACED.test(line) && close.includes(words.join("")));
  };
}

/** Whether a line of the old deck stands in the new one, in any box, table or notes of it. */
function standsIn(was: DeckModel, now: DeckModel): (line: string) => boolean {
  const lines = now.slides.flatMap(slideLines);
  const whole = wholeIn(lines);
  const stood = wholeIn(was.slides.flatMap(slideLines));
  const bags = lines.map((l) => ({ bag: bagOf(l), like: stood(l) ? TWIN : LIKE }));
  return (line) => {
    const own = bagOf(line);
    return whole(line) || (wordsIn(line).length >= WORDS && bags.some((b) => similarity(own, b.bag) >= b.like));
  };
}

const OF_NOTES = "of the speaker notes";
const IN: Readonly<Partial<Record<Thing["kind"], string>>> = { "speaker notes": OF_NOTES, table: "of the table" };

/** What is gone of a thing the deck has no more: nothing where all its lines stand, the thing itself where none does, else each line that does not. */
export function goneOf(was: DeckModel, now: DeckModel): (t: Thing) => readonly Thing[] {
  const is = standsIn(was, now);
  return (t) => {
    const { lines, ...rest } = t;
    if (lines === undefined || lines.length === 0) return [t];
    const gone = lines.filter((l) => !is(l));
    return gone.length === lines.length ? [t] : gone.map((line) => ({ ...rest, kind: "line", same: line, words: line, place: IN[t.kind] ?? "" }));
  };
}

/** The share of a slide's lines that stand on one new slide, from which on it was merged into that one, and the fewest. */
const MERGED = 0.6;
const LINES = 2;
/** Past this many lines gone of slides that were merged, they were cut on purpose. */
const DROPPED = 3;

/** A slide's lines but its title's, which a slide put into another gives up. */
const ownLines = (s: SlideModel): string[] => {
  const title = new Set((titleText(s) ?? "").split("↵").map((l) => l.trim()));
  return slideLines(s).filter((l) => !title.has(l));
};

/** The lines that stand nowhere, of slides merged with others into one, but those of the things `told` as gone. */
export function droppedInMerging(was: DeckModel, now: DeckModel, told: readonly Thing[]): Thing[] {
  const held = now.slides.map((s) => wholeIn(slideLines(s)));
  /** The new slide that holds most of an old one's lines, by its place; none that holds enough of them. */
  const into = (s: SlideModel): number => {
    const lines = ownLines(s);
    const shares = held.map((has) => (lines.length < LINES ? 0 : lines.filter(has).length / lines.length));
    const most = Math.max(0, ...shares);
    return most < MERGED ? -1 : shares.indexOf(most);
  };
  const merged = [...Map.groupBy(was.slides, into)].filter(([at, from]) => at >= 0 && from.length > 1);
  if (merged.length === 0) return [];
  const is = standsIn(was, now);
  const said = new Set(told.flatMap((t) => (t.lines ?? [t.same]).map((l) => `${t.home} ${l}`)));
  return merged.flatMap(([, from]) => {
    const gone = from.flatMap((s) => {
      const home = slideName(was, s);
      const notes = new Set(bodyLines(s.notes?.body ?? null));
      return ownLines(s).filter((l) => !is(l) && !said.has(`${home} ${l}`)).map((line): Thing => ({ kind: "line", home, same: line, words: line, place: notes.has(line) ? OF_NOTES : "", beside: [] }));
    });
    return gone.length > DROPPED ? [] : gone;
  });
}
