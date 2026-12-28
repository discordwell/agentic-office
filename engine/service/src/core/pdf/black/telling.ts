// Whether a text gives away words that are blacked out: all of those asked for, however they are written together; and of
// words that stood under a box two of them together, one that stands alone, or a text that is nothing but some of them.

/** The letters and figures of a text alone, small and without accents, as words are compared. */
export const flat = (text: string): string => text.normalize("NFKD").toLowerCase().replace(/[^\p{L}\p{N}]/gu, "");
/** The words of a text, small and without accents; a figure that stands at a word is one of its own. */
export const wordsOf = (text: string): string[] => text.normalize("NFKD").replace(/[\p{M}\u00ad\u200b]/gu, "").toLowerCase().match(/\p{L}+|\p{N}+/gu) ?? [];
const has = (long: readonly string[], short: readonly string[]): boolean => long.some((_, i) => short.every((w, k) => long[i + k] === w));
/** Words of so many letters written together are found as they are; fewer are too often a part of others. */
const GLUED = 6;

/** The letters and figures of a text as words are compared, each with where it stands and with the word it is of. */
function lettersOf(text: string): { readonly ch: string; readonly from: number; readonly to: number; readonly word: number }[] {
  const out: ReturnType<typeof lettersOf> = [];
  let [from, word, last] = [0, 0, ""];
  for (const c of text) {
    for (const ch of c.normalize("NFKD").replace(/[\p{M}\u00ad\u200b]/gu, "").toLowerCase()) {
      const kind = /\p{L}/u.test(ch) ? "letter" : /\p{N}/u.test(ch) ? "figure" : "";
      if (kind !== last) word++;
      last = kind;
      if (kind !== "") out.push({ ch, from, to: from + c.length, word });
    }
    from += c.length;
  }
  return out;
}

export class Telling {
  /** Words that tell as a whole. */
  private readonly whole: readonly (readonly string[])[];
  /** Words that stood under a box, a run of them for each line, which tell by a part of them too. */
  private readonly runs: readonly (readonly string[])[];
  constructor(whole: readonly string[], under: readonly string[] = []) {
    this.whole = whole.map(wordsOf).filter((r) => r.length > 0);
    // Two letters that stood under a box are in too many texts to tell of them.
    this.runs = under.map(wordsOf).filter((r) => r.join("").length > 2);
  }

  /** Whether there are any words to tell of. */
  get any(): boolean {
    return this.whole.length + this.runs.length > 0;
  }

  /** Whether the text has any of the words that tell as a whole. */
  all(text: string): boolean {
    const [said, together] = [wordsOf(text), flat(text)];
    return this.whole.some((w) => has(said, w) || (w.length > 1 && w.join("").length >= GLUED && together.includes(w.join(""))));
  }

  /** The text with "\u2026" for each of the words that tell as a whole, so that none of them stands in it. */
  without(text: string): string {
    if (!this.all(text)) return text;
    const letters = lettersOf(text);
    const spans = this.whole.flatMap((words) => {
      const want = [...words.join("")];
      return letters.flatMap((l, i): [number, number][] => {
        const last = i + want.length - 1;
        const end = letters[last];
        if (end === undefined || !want.every((ch, k) => letters[i + k]?.ch === ch)) return [];
        const apart = letters[i - 1]?.word !== l.word && letters[last + 1]?.word !== end.word;
        return apart || (words.length > 1 && want.length >= GLUED) ? [[l.from, end.to]] : [];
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
    return this.all(text) || this.whole.some((w) => w.join("").length >= GLUED && together.includes(w.join("")));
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
