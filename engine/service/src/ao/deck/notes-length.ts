// How long the speaker notes of a deck are, for deck.md's second line and a save's answer: the words, the minutes they
// take aloud, and the slide that takes far more than its share. Notes of slides joined into one, laid end to end, are a
// talk twice as long as was asked, which no count of slides shows.
const PER_MINUTE = 140;
/** Chinese and Japanese are counted by their signs, as neither parts its words; Japanese has more of them to a word. */
const SIGN = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}]/gu;
const KANA = /[\p{Script=Hiragana}\p{Script=Katakana}]/u;
const HAN_PER_MINUTE = 240;
const KANA_PER_MINUTE = 300;
/** Scripts that write a sentence with no space between its words. */
const UNPARTED = /[\p{Script=Thai}\p{Script=Lao}\p{Script=Khmer}\p{Script=Myanmar}]/u;
/** A slide is named where its notes are longer than this many words, and than twice the average of those with notes. */
const LONG = 200;

export interface SlideNotes {
  readonly slide: number;
  readonly text: string;
}
interface Length {
  readonly words: number;
  readonly signs: number;
  readonly minutes: number;
}

const wordsIn = (text: string): number =>
  UNPARTED.test(text)
    ? [...new Intl.Segmenter(undefined, { granularity: "word" }).segment(text)].filter((x) => x.isWordLike === true).length
    : text.split(/\s+/u).filter((x) => /[\p{L}\p{N}]/u.test(x)).length;

function lengthOf(text: string): Length {
  const signs = text.match(SIGN)?.length ?? 0;
  const words = wordsIn(text.replace(SIGN, " "));
  return { words, signs, minutes: words / PER_MINUTE + signs / (KANA.test(text) ? KANA_PER_MINUTE : HAN_PER_MINUTE) };
}

const counted = (n: number): string => n.toLocaleString("en-US");
const plural = (n: number, one: string): string => `${counted(n)} ${one}${n === 1 ? "" : "s"}`;

/** `notes on 6 slides, 1,434 words, about 10 min aloud (slide 2: 721)`; the count of slides alone where none has any. */
export function notesSaid(notes: readonly SlideNotes[]): string {
  const held = notes.map((x) => ({ slide: x.slide, ...lengthOf(x.text) })).filter((x) => x.minutes > 0);
  const on = `notes on ${plural(held.length, "slide")}`;
  if (held.length === 0) return on;
  const sum = (of: (x: Length) => number): number => held.reduce((n, x) => n + of(x), 0);
  const [words, signs, minutes] = [sum((x) => x.words), sum((x) => x.signs), sum((x) => x.minutes)];
  const bySigns = signs > words;
  const size = bySigns ? plural(signs, "character") : plural(words, "word");
  const time = minutes < 1 ? "under 1 min" : `about ${Math.round(minutes)} min`;
  const long = held.filter((x) => x.minutes > LONG / PER_MINUTE && x.minutes > (2 * minutes) / held.length);
  const named = long.map((x) => `slide ${x.slide}: ${counted(bySigns ? x.signs : x.words)}`).join(", ");
  return `${on}, ${size}, ${time} aloud${named === "" ? "" : ` (${named})`}`;
}
