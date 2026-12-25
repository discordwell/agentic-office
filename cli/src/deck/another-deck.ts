// Whether a deck a session was given has become a deck about something else, as one made by writing over a copy: most of
// its lines are new, few of the old ones are left even in other words, and few of the names and figures of the lines
// that changed are in the new ones. A deck brought up to date keeps its lines nearly as they were, a translated or a
// shortened one its names and figures, or its figures alone where the names have others in that language.
import { keyOf, type DeckSaid } from "./deck-said.ts";

/** Lines of this many words are compared; a shorter one is a label. */
const WORDS = 3;
/** With fewer names and figures gone from its lines a deck could as well be put into another language. */
const MARKS = 3;
/** The share of the changed lines' figures from which on it is the same matter in other words. */
const SAME_FIGURES = 0.7;
/** Past this many lines a deck is not compared. */
const MOST = 1_500;

const wordsOf = (key: string): Set<string> => new Set(key.toLowerCase().split(" ").filter((w) => w.length > 3 || /\d/u.test(w)));

/** Whether two lines say much the same: half of the words of the longer are in the other. */
function close(a: ReadonlySet<string>, b: ReadonlySet<string>): boolean {
  let both = 0;
  for (const w of a) if (b.has(w)) both++;
  return both * 2 >= Math.max(a.size, b.size, 1);
}

const FIGURE = /\d{1,3}(?:[ \u00a0\u202f]\d{3})+(?!\d)|\d[\d.,]*\d|\p{Sc}\s?\d|\d\s?[%\p{Sc}]/gu;
const NAME = /(?<=[\p{Ll}\p{N},] )\p{Lu}[\p{L}'’-]{2,}/gu;

/** The names and figures its lines hold: a word with a capital in the middle of a sentence, a number of two digits or with a sign. */
export function marksIn(lines: readonly string[]): Set<string> {
  const small = new Set(lines.flatMap((l) => l.match(/(?<![\p{L}])\p{Ll}[\p{L}'’-]{2,}/gu) ?? []));
  return new Set(
    lines.flatMap((l) => [...(l.match(FIGURE) ?? []).map((f) => f.replace(/[\s.,]/gu, "")), ...(l.match(NAME) ?? []).filter((w) => !small.has(w.toLowerCase()))]),
  );
}

const isFigure = (mark: string): boolean => /\d/u.test(mark);

const linesIn = (d: DeckSaid): string[] => d.slides.flatMap((s) => s.lines);
const share = (n: number, of: number): number => (of === 0 ? 0 : n / of);

export function isAnother(was: DeckSaid, now: DeckSaid): boolean {
  const [old, own] = [linesIn(was), linesIn(now)];
  if (was.slides.length < 3 || now.slides.length < 3 || old.length + own.length > MOST) return false;
  const keyed = (ls: readonly string[]): Set<string>[] =>
    [...new Set(ls.map(keyOf))].filter((k) => k.split(" ").length >= WORDS).map(wordsOf);
  const [olds, owns] = [keyed(old), keyed(own)];
  const fresh = owns.filter((l) => !olds.some((o) => close(l, o))).length;
  const stand = olds.filter((o) => owns.some((l) => close(l, o))).length;
  if (share(fresh, owns.length) < 0.5 || share(stand, olds.length) > 0.5) return false;
  // A line that stands as it was says nothing of the others, as a table nobody has come to yet.
  const [before, after] = [new Set(old.map(keyOf)), new Set(own.map(keyOf))];
  const [oldMarks, ownMarks] = [marksIn(old.filter((l) => !after.has(keyOf(l)))), marksIn(own.filter((l) => !before.has(keyOf(l))))];
  const left = (marks: readonly string[]): number => share(marks.filter((m) => ownMarks.has(m)).length, marks.length);
  const figures = [...oldMarks].filter(isFigure);
  return oldMarks.size >= MARKS && left([...oldMarks]) <= 0.5 && !(figures.length >= MARKS && left(figures) >= SAME_FIGURES);
}
