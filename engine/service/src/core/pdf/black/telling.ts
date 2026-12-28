// Whether a text gives away words that are blacked out: two of them together, one that stands alone, or a text that is
// nothing but some of them.
const wordsOf = (text: string): string[] => text.normalize("NFKC").toLowerCase().replace(/[\u00ad\u200b]/gu, "").match(/[\p{L}\p{N}]+/gu) ?? [];

const has = (long: readonly string[], short: readonly string[]): boolean => long.some((_, i) => short.every((w, k) => long[i + k] === w));

export class Telling {
  /** Words that tell as a whole. */
  private readonly whole: readonly (readonly string[])[];
  /** Words that stood under a box, a run of them for each line, which tell by a part of them too. */
  private readonly runs: readonly (readonly string[])[];
  constructor(whole: readonly string[], under: readonly string[] = []) {
    [this.whole, this.runs] = [whole, under].map((texts) => texts.map(wordsOf).filter((r) => r.length > 0)) as [string[][], string[][]];
  }

  /** Whether there are any words to tell of. */
  get any(): boolean {
    return this.whole.length + this.runs.length > 0;
  }

  /** Whether the text has any of the words: all of those that tell as a whole, all of a short run, or `least` together of a longer: two of them, or three where the text is a program's and has ordinary words of its own. */
  by(text: string, least: 2 | 3 = 2): boolean {
    const said = wordsOf(text);
    if (said.length === 0) return false;
    if (this.whole.some((w) => has(said, w))) return true;
    return this.runs.some((run) => {
      if (run.length <= 2) return has(said, run) || (said.length < run.length && has(run, said) && said.join("").length > 3);
      if (said.length === 1) return run.includes(said[0] ?? "") && (said[0]?.length ?? 0) > 3;
      return run.some((_, i) => i + least <= run.length && run.slice(i, i + least).join("").length > 5 && has(said, run.slice(i, i + least)));
    });
  }
}
