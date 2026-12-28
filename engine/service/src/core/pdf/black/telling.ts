// Whether a text gives away words that are blacked out: all of those asked for, however they are written together; and of
// words that stood under a box two of them together, one that stands alone, or a text that is nothing but some of them.

import { UNSPACED } from "../../threeway/index.ts";

/** Letters that are others with a mark through or beside them, or at a word's end, which Unicode takes for letters of their own. */
const PLAIN: Readonly<Record<string, string>> = { ς: "σ", ß: "ss", ø: "o", ł: "l", đ: "d", ð: "d", þ: "th", æ: "ae", œ: "oe", ı: "i", ſ: "s" };
/** Marks over and under letters without which a word is the same: accents, the points of Hebrew and Arabic, and the line that draws an Arabic word out. Those of other scripts are vowels. */
const ACCENTS = /[\u0300-\u036f\u0483-\u0487\u0591-\u05c7\u0640\u064b-\u065f\u0670\u1ab0-\u1aff\u1dc0-\u1dff\ufe20-\ufe2f\p{Default_Ignorable_Code_Point}]/gu;
/** A text with its letters taken apart into what they are made of. Letters of Hangul that stand by themselves stay as they are, and are no part of a syllable beside them. */
const apart = (text: string): string => text.replace(/[^\u3131-\u318e\uffa1-\uffdc]+/gu, (t) => t.normalize("NFKD"));
/** A text small, without accents and without what nobody sees of it. */
const plain = (text: string): string => apart(text).replace(ACCENTS, "").toLowerCase().replace(/[ςßøłđðþæœıſ]/gu, (c) => PLAIN[c] ?? c);

/** Whether a letter is of a script that sets no blank between words, or puts others to a name: such a word has no end that can be seen. */
export const isRunOn = (letter: string | undefined): boolean => letter !== undefined && (UNSPACED.test(letter) || /[\p{Script=Hangul}\u3099\u309a\u30fc]/u.test(letter));
/** What stands after the letter it belongs to: marks, the vowels of Thai and Lao that are written behind it, the end of a syllable of Hangul. */
export const BEHIND = "\\p{M}\\u0e30\\u0e32\\u0e33\\u0e45\\u0eb0\\u0eb2\\u0eb3\\u11a8-\\u11ff";
/** What stands before the letter it belongs to: vowels of Thai and Lao, and the sign that puts a letter of Khmer or Burmese under another. */
export const AHEAD = "\\u0e40-\\u0e44\\u0ec0-\\u0ec4\\u17d2\\u1039";
/** Two parts of one letter: also a vowel of Thai or Lao that is written before it, a letter of Khmer or Burmese under another, and the beginning of a syllable with its vowel. */
const ONE = new RegExp(`^(?:.[${BEHIND}]|[${AHEAD}].|[\\u1100-\\u115f][\\u1160-\\u11a7])`, "u");
/** Whether two letters of a text that is taken apart belong together, as a letter and its vowel do: no word begins or ends between them. */
export const isOne = (before: string | undefined, after: string | undefined): boolean => before !== undefined && after !== undefined && ONE.test(before + after);
/** Whether letters have those of some words, which neither begin nor end within one of them. */
function hasRun(letters: string, words: string): boolean {
  for (let i = letters.indexOf(words); i >= 0; i = letters.indexOf(words, i + 1)) if (!isOne(letters[i - 1], letters[i]) && !isOne(letters[i + words.length - 1], letters[i + words.length])) return true;
  return false;
}
const runsOn = (word: string): boolean => isRunOn([...word][0]) || isRunOn([...word].at(-1));

/** The letters and figures of a text alone, small and without accents, as words are compared. */
export const flat = (text: string): string => plain(text).replace(/[^\p{L}\p{M}\p{N}]/gu, "");
/** Whether a blank beside a letter says nothing of how a name is spelt: its script sets none, or joins its letters, between which a page's reader sees blanks that are none. */
const isLoose = (letter: string): boolean => isRunOn(letter) || /[\p{Script=Arabic}\p{Script=Syriac}]/u.test(letter);
/** A text small, with its accents, and with a blank where words part, but in a script where that says nothing. */
const spelt = (text: string): string =>
  apart(text)
    .replace(/[\u0640\p{Default_Ignorable_Code_Point}]/gu, "")
    .toLowerCase()
    .replaceAll("ς", "σ")
    .replace(/(?<=([\p{L}\p{M}\p{N}])?)[^\p{L}\p{M}\p{N}]+(?=([\p{L}\p{N}])?)/gu, (_, a: string | undefined, b: string | undefined) => (a === undefined || b === undefined || isLoose(a) || isLoose(b) ? "" : " "));
/** The ways a text may be meant to be spelt: a hyphen at a line's end may be the word's own. */
const waysOf = (text: string): string[] => [spelt(text), spelt(text.replace(/[-\u00ad\u2010]\s+/gu, ""))];
/** Whether a text is letters that are all set apart, as in a heading or on a curve: no blank of it says more than another. */
const isSpaced = (way: string): boolean => /^\p{L}\p{M}*(?: \p{L}\p{M}*){2,}$/u.test(way);
/** Whether so few figures are asked for that they are one number only where they stand together: apart they are several, as in the rows of a table. */
export const isShort = (letters: string): boolean => /^\p{N}{1,3}$/u.test(letters);
/**
 * Whether words that were asked for as one, "Ina", are only the letters of ordinary ones where they were found, "in a":
 * a blank parts them before a small letter, where the word asked for has no capital.
 */
export function isOrdinary(said: string, asked: string): boolean {
  if (/[^\p{L}\p{M}]/u.test(asked.trim()) || isSpaced(spelt(said))) return false;
  const own = [...asked.trim().normalize("NFC")];
  return [...said.normalize("NFC").matchAll(/(?<![-\u00ad\u2010])[ \t\r\n\u00a0]+(?=\p{Ll})/gu)].some((m) => !/\p{Lu}/u.test(own[[...said.normalize("NFC").slice(0, m.index).replace(/[^\p{L}\p{M}]/gu, "")].length] ?? ""));
}
/** Words found in a text or on a page: from which of its signs to which, and what stands there. */
export interface Place {
  readonly from: number;
  readonly to: number;
  readonly said: string;
}
/** In how many places words were found that are spelt otherwise than any of those asked for, with other accents or with other blanks. Two that find a part of one place have found one. */
export function othersIn(places: readonly Place[], asked: readonly string[]): number {
  // In capitals some letters are written as two.
  const [ways, capitals] = [new Set(asked.flatMap(waysOf)), new Set(asked.flatMap((a) => waysOf(a.toUpperCase())))];
  const together = new Set([...ways, ...capitals].map((w) => w.replaceAll(" ", "")));
  const exact = places.filter((p) => waysOf(p.said).some((w) => ways.has(w) || (p.said === p.said.toUpperCase() && capitals.has(w)) || (isSpaced(w) && together.has(w.replaceAll(" ", "")))));
  const others = places.filter((p) => !exact.some((e) => e.from <= p.from && e.to >= p.to)).sort((a, b) => a.from - b.from);
  let [n, end] = [0, -1];
  for (const { from, to } of others) {
    if (from >= end) n++;
    end = Math.max(end, to);
  }
  return n;
}
/** The words of a text, small and without accents; a figure that stands at a word is one of its own. */
export const wordsOf = (text: string): string[] => plain(text).match(/[\p{L}\p{M}]+|\p{N}+/gu) ?? [];
const has = (long: readonly string[], short: readonly string[]): boolean => long.some((_, i) => short.every((w, k) => long[i + k] === w));
/** Whether some of a text's words one after another have these letters and no other, however either is parted into words. */
function hasTogether(words: readonly string[], letters: string): boolean {
  return words.some((_, i) => {
    let at = 0;
    for (let k = i; at < letters.length; k++) {
      const word = words[k];
      if (word === undefined || !letters.startsWith(word, at)) return false;
      at += word.length;
    }
    return true;
  });
}

/** A text as it is, with `\\n` for a line's end, as a line of a file is written, and without the raised numbers of notes, each with every sign at its place. */
const readings = (text: string): string[] => [...new Set([text, text.replaceAll("\\n", " \n"), text.replace(/[\u00b2\u00b3\u00b9\u2070-\u2079]/gu, "\u200b")])];
/** Words of so many letters written together are found within a longer one too; fewer are too often a part of others. */
const GLUED = 6;
/** So many letters in a longer word are likely the word itself with an ending; fewer stand in many. */
export const ENDED = 4;

/** What every program calls the states of a button. */
const STATES: ReadonlySet<string> = new Set(["Yes", "On", "Off"]);

/** The letters and figures of a text as words are compared, each with where it stands, an accent that follows it included, and with the word it is of. */
function lettersOf(text: string): { readonly ch: string; readonly from: number; to: number; readonly word: number }[] {
  const out: ReturnType<typeof lettersOf> = [];
  let [from, word, last] = [0, 0, ""];
  for (const c of text) {
    for (const ch of plain(c)) {
      const kind = /[\p{L}\p{M}]/u.test(ch) ? "letter" : /\p{N}/u.test(ch) ? "figure" : "";
      if (kind !== last) word++;
      last = kind;
      if (kind !== "") out.push({ ch, from, to: from + c.length, word });
    }
    const letter = last === "letter" && /^[\p{M}\u0640]/u.test(c) ? out.at(-1) : undefined;
    if (letter !== undefined) letter.to = from + c.length;
    from += c.length;
  }
  return out;
}

interface Whole {
  readonly text: string;
  readonly letters: string;
  readonly runsOn: boolean;
  readonly within: boolean;
}

interface Found extends Place {
  readonly of: Whole;
  readonly how: How;
}
/** How a text has the letters of some words: as these, as a part of a longer word, or as ordinary words that are parted otherwise. The last two are left. */
export type How = "whole" | "longer" | "ordinary";

export class Telling {
  /** Texts that tell as a whole, each by its letters; `within`: also where they stand in a longer word. */
  private readonly whole: readonly Whole[];
  /** Words that stood under a box, a run of them for each line, which tell by a part of them too. */
  private readonly runs: readonly (readonly string[])[];
  constructor(whole: readonly string[], under: readonly string[] = []) {
    this.whole = whole.flatMap((text) => {
      const letters = flat(text);
      return letters === "" ? [] : [{ text, letters, runsOn: runsOn(letters), within: wordsOf(text).length > 1 && letters.length >= GLUED }];
    });
    // Two letters that stood under a box are in too many texts to tell of them.
    this.runs = under.map(wordsOf).filter((r) => r.join("").length > 2);
  }

  /** Whether there are any words to tell of. */
  get any(): boolean {
    return this.whole.length + this.runs.length > 0;
  }

  /** Those of the words that tell as a whole that the text has, however it parts them; `apart`: only where they stand as words of their own. */
  those(text: string, apart = false): string[] {
    const near = this.near(text, apart);
    // A word that stands there only in several may be none.
    return near.filter((w) => w.runsOn || w.within || wordsOf(text).includes(w.letters) || this.found(text).some((f) => f.of === w && f.how === "whole")).map((w) => w.text);
  }
  /** Those whose letters the text has, whatever stands between them. */
  private near(text: string, apart: boolean): Whole[] {
    if (this.whole.length === 0) return [];
    const read = readings(text).map((t) => [wordsOf(t), flat(t)] as const);
    return this.whole.filter((w) => read.some(([said, together]) => (isShort(w.letters) ? said.includes(w.letters) : hasTogether(said, w.letters)) || ((w.runsOn || (w.within && !apart)) && hasRun(together, w.letters))));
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
    return !STATES.has(name) && this.those(name).some((w) => flat(w) === flat(name) || (flat(w).match(/[\p{L}\p{M}]/gu) ?? []).length >= 4);
  }

  /** Where a text has the words that tell as a whole, and what stands there. */
  private places(text: string): Place[] {
    return this.all(text) ? this.found(text).filter((f) => f.how === "whole") : [];
  }
  /** How else a text has the letters of the words, where it is left as it is. */
  kept(text: string): ReadonlySet<How> {
    const letters = flat(text);
    return new Set(this.whole.some((w) => letters.includes(w.letters)) ? this.found(text).flatMap((f) => (f.how === "whole" ? [] : [f.how])) : []);
  }
  /** Every place where a text has the letters of the words, and as what. */
  private found(text: string): Found[] {
    return readings(text).flatMap((read) => {
      const letters = lettersOf(read);
      return this.whole.flatMap((w) => {
        const want = [...w.letters];
        return letters.flatMap((l, i): Found[] => {
          const last = i + want.length - 1;
          const end = letters[last];
          if (end === undefined || !want.every((ch, k) => letters[i + k]?.ch === ch) || isOne(letters[i - 1]?.ch, l.ch) || isOne(end.ch, letters[last + 1]?.ch)) return [];
          const alone = letters[i - 1]?.word !== l.word && letters[last + 1]?.word !== end.word;
          if (isShort(w.letters) && l.word !== end.word) return [];
          const place = { from: l.from, to: end.to, said: read.slice(l.from, end.to), of: w };
          // One word with an ending is told as longer; the ends of two that stand side by side are nothing.
          if (!alone && !w.runsOn && !w.within) return l.word === end.word && want.length >= ENDED ? [{ ...place, how: "longer" }] : [];
          if (alone && isOrdinary(place.said, w.text)) return [{ ...place, how: "ordinary" }];
          // Where they stand in a longer word, all of that goes.
          const [from, to] = alone || w.runsOn ? [l.from, end.to] : [letters.find((x) => x.word === l.word)?.from ?? l.from, letters.findLast((x) => x.word === end.word)?.to ?? end.to];
          return [{ from, to, said: read.slice(from, to), of: w, how: "whole" }];
        });
      });
    });
  }

  /** In how many places a text has the words that tell as a whole spelt otherwise than any of them is. */
  otherwise(text: string): number {
    return othersIn(this.places(text), this.whole.map((w) => w.text));
  }

  /** Whether the name that somebody gave to a property says them: one word of a longer text that stood under a box is too common to tell of it. */
  keyed(name: string): boolean {
    const words = wordsOf(name);
    return this.all(name) || (this.by(name) && (words.length > 1 || this.runs.some((run) => run.length === 1 && run[0] === words[0])));
  }

  /** The text with "\u2026" for each of the words that tell as a whole, so that none of them stands in it. */
  without(text: string): string {
    if (!this.all(text)) return text;
    let [out, at] = ["", 0];
    for (const { from, to } of this.places(text).sort((a, b) => a.from - b.from)) {
      if (from >= at) out += `${text.slice(at, from)}\u2026`;
      at = Math.max(at, to);
    }
    out += text.slice(at);
    return this.all(out) ? "\u2026" : out;
  }

  /** Whether the letters of a drawing have any of them, whose blanks are not sure: a long word may stand in one with another. */
  drawn(text: string): boolean {
    const together = flat(text);
    return this.all(text) || this.whole.some((w) => w.letters.length >= GLUED && hasRun(together, w.letters));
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
