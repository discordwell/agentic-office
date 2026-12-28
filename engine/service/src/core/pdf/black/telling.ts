// Whether a text gives away words that are blacked out: all of those asked for, however they are written together; and of
// words that stood under a box two of them together, one that stands alone, or a text that is nothing but some of them.

import { UNSPACED } from "../../threeway/index.ts";

/** Letters that are others with a mark through or beside them, or at a word's end, which Unicode takes for letters of their own. */
const PLAIN: Readonly<Record<string, string>> = { ς: "σ", ß: "ss", ø: "o", ł: "l", đ: "d", ð: "d", þ: "th", æ: "ae", œ: "oe", ı: "i", ſ: "s" };
/** Marks over and under letters without which a word is the same: accents, and the points of Hebrew and Arabic. Those of other scripts are vowels. */
const ACCENTS = /[\u0300-\u036f\u0483-\u0487\u0591-\u05c7\u064b-\u065f\u0670\u1ab0-\u1aff\u1dc0-\u1dff\ufe20-\ufe2f\p{Default_Ignorable_Code_Point}]/gu;
/** A text small, without accents and without what nobody sees of it. */
const plain = (text: string): string => text.normalize("NFKD").replace(ACCENTS, "").toLowerCase().replace(/[ςßøłđðþæœıſ]/gu, (c) => PLAIN[c] ?? c);

/** Whether a letter is of a script that sets no blank between words, or puts others to a name: such a word has no end that can be seen. */
export const isRunOn = (letter: string | undefined): boolean => letter !== undefined && (UNSPACED.test(letter) || /\p{Script=Hangul}/u.test(letter));
const runsOn = (word: string): boolean => isRunOn([...word][0]) || isRunOn([...word].at(-1));

/** The letters and figures of a text alone, small and without accents, as words are compared. */
export const flat = (text: string): string => plain(text).replace(/[^\p{L}\p{M}\p{N}]/gu, "");
/** The words of a text, small and without accents; a figure that stands at a word is one of its own. */
export const wordsOf = (text: string): string[] => plain(text).match(/[\p{L}\p{M}]+|\p{N}+/gu) ?? [];
const has = (long: readonly string[], short: readonly string[]): boolean => long.some((_, i) => short.every((w, k) => long[i + k] === w));

const unseen = (s: string): string => "\u200b".repeat(s.length);
/**
 * The ways to read a text, each with every sign at its place: as it is; with `\\n` for a line's end, as a line of a file is
 * written; with a word that a hyphen parts at a line's end in one, a figure without the signs between its thousands and a
 * word that is set letter by letter together; and with nothing for an apostrophe in a word.
 */
function readings(text: string): string[] {
  const lines = text.replaceAll("\\n", " \n");
  const whole = lines
    .replace(/(?<=\p{L})(?:[-\u2010]\s+|\u0002\s*)(?=\p{L})/gu, unseen)
    .replace(/(?<=\p{N})[.,'\u2019\u00a0\u202f ](?=\p{N}{3}(?!\p{N}))/gu, unseen)
    .replace(/(?<=(?<!\p{L})\p{L}) (?=\p{L}(?!\p{L}))/gu, unseen);
  return [...new Set([text, lines, whole, whole.replace(/(?<=\p{L})['\u2019](?=\p{L})/gu, unseen)])];
}
/** Words of so many letters written together are found as they are; fewer are too often a part of others. */
const GLUED = 6;

/** What every program calls the states of a button. */
const STATES: ReadonlySet<string> = new Set(["Yes", "On", "Off"]);

/** The letters and figures of a text as words are compared, each with where it stands and with the word it is of. */
function lettersOf(text: string): { readonly ch: string; readonly from: number; readonly to: number; readonly word: number }[] {
  const out: ReturnType<typeof lettersOf> = [];
  let [from, word, last] = [0, 0, ""];
  for (const c of text) {
    for (const ch of plain(c)) {
      const kind = /[\p{L}\p{M}]/u.test(ch) ? "letter" : /\p{N}/u.test(ch) ? "figure" : "";
      if (kind !== last) word++;
      last = kind;
      if (kind !== "") out.push({ ch, from, to: from + c.length, word });
    }
    from += c.length;
  }
  return out;
}

export class Telling {
  /** Words that tell as a whole, each in the ways it is read. */
  private readonly whole: readonly { readonly text: string; readonly words: readonly (readonly string[])[] }[];
  /** Words that stood under a box, a run of them for each line, which tell by a part of them too. */
  private readonly runs: readonly (readonly string[])[];
  constructor(whole: readonly string[], under: readonly string[] = []) {
    this.whole = whole.flatMap((text) => {
      const words = readings(text).map(wordsOf).filter((r) => r.length > 0);
      return words.length === 0 ? [] : [{ text, words: [...new Map(words.map((w) => [w.join(" "), w])).values()] }];
    });
    // Two letters that stood under a box are in too many texts to tell of them.
    this.runs = under.map(wordsOf).filter((r) => r.join("").length > 2);
  }

  /** Whether there are any words to tell of. */
  get any(): boolean {
    return this.whole.length + this.runs.length > 0;
  }

  /** Those of the words that tell as a whole that the text has; `apart`: only where they stand as words of their own. */
  those(text: string, apart = false): string[] {
    if (this.whole.length === 0) return [];
    const read = readings(text).map((t) => [wordsOf(t), flat(t)] as const);
    return this.whole.filter(({ words }) => words.some((w) => read.some(([said, together]) => has(said, w) || ((runsOn(w.join("")) || (!apart && w.length > 1 && w.join("").length >= GLUED)) && together.includes(w.join("")))))).map((w) => w.text);
  }
  /** Whether the text has any of them. */
  all(text: string): boolean {
    return this.those(text).length > 0;
  }

  /**
   * Whether a name that a program gave to something says one of them: as all of it, or as a word of four letters or more.
   * A figure or a short word stands in too many of them, as 12 in F12.
   */
  named(name: string): boolean {
    return !STATES.has(name) && this.those(name, true).some((w) => flat(w) === flat(name) || (flat(w).match(/[\p{L}\p{M}]/gu) ?? []).length >= 4);
  }

  /** The text with "\u2026" for each of the words that tell as a whole, so that none of them stands in it. */
  without(text: string): string {
    if (!this.all(text)) return text;
    const spans = readings(text).flatMap((read) => {
      const letters = lettersOf(read);
      return this.whole.flatMap((w) => w.words).flatMap((words) => {
        const want = [...words.join("")];
        return letters.flatMap((l, i): [number, number][] => {
          const last = i + want.length - 1;
          const end = letters[last];
          if (end === undefined || !want.every((ch, k) => letters[i + k]?.ch === ch)) return [];
          const apart = letters[i - 1]?.word !== l.word && letters[last + 1]?.word !== end.word;
          if (apart || runsOn(words.join(""))) return [[l.from, end.to]];
          // Where they stand in a longer word, all of that goes.
          return words.length > 1 && want.length >= GLUED ? [[letters.find((x) => x.word === l.word)?.from ?? l.from, letters.findLast((x) => x.word === end.word)?.to ?? end.to]] : [];
        });
      });
    });
    let [out, at] = ["", 0];
    for (const [from, to] of spans.sort((a, b) => a[0] - b[0])) {
      if (from >= at) out += `${text.slice(at, from)}\u2026`;
      at = Math.max(at, to);
    }
    out += text.slice(at);
    return this.all(out) ? "\u2026" : out;
  }

  /** Whether the letters of a drawing have any of them, whose blanks are not sure: a long word may stand apart, letter by letter. */
  drawn(text: string): boolean {
    const together = flat(text);
    return this.all(text) || this.whole.some(({ words }) => words.some((w) => w.join("").length >= GLUED && together.includes(w.join(""))));
  }

  /**
   * Whether the text has any of the words: all of those that tell as a whole, all of a short run, or `least` together of
   * a longer: two of them, or three where the text is a program's and has ordinary words of its own.
   */
  by(text: string, least: 2 | 3 = 2): boolean {
    if (this.all(text)) return true;
    const said = wordsOf(text);
    if (said.length === 0) return false;
    return this.runs.some((run) => {
      if (run.length <= 2) return has(said, run) || (said.length < run.length && has(run, said) && said.join("").length > 3);
      if (said.length === 1) return run.includes(said[0] ?? "") && (said[0]?.length ?? 0) > 3;
      return run.some((_, i) => i + least <= run.length && run.slice(i, i + least).join("").length > 5 && has(said, run.slice(i, i + least)));
    });
  }
}
