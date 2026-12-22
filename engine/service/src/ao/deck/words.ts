// A line's changed words as one doc.edit: the words between the line's unchanged head and tail, so the edit names
// what changed and not the whole line, as the typed tools ask ("send a phrase"). Words the agent kept keep their
// marks and their spaces as the file has them, and `occurrence` tells a phrase that the line holds more than once.

/** A text's words and the spaces between them, in order: joined, they are the text. */
const tokens = (s: string): string[] => s.match(/\s+|[^\s]+/gu) ?? [];

const countOf = (text: string, part: string): number => {
  let n = 0;
  for (let at = text.indexOf(part); at >= 0; at = text.indexOf(part, at + 1)) n++;
  return n;
};

export interface WordEdit {
  readonly expect: string;
  readonly replace: string;
  /** Which of the line's equal phrases, from 1; absent when the phrase occurs once. */
  readonly occurrence?: number;
  /**
   * A line holds the exact words: the engine folds look-alike characters unless told, and would find a space turned
   * to a no-break space no change.
   */
  readonly exact: true;
}

/**
 * The run of tokens between the texts' common head and tail, widened by a word when it holds none (words only added,
 * or only spaces changed), so the phrase is never empty; null when the texts are the same.
 */
export function wordEdit(before: string, after: string): WordEdit | null {
  if (before === after) return null;
  const [a, b] = [tokens(before), tokens(after)];
  let head = 0;
  while (head < a.length && head < b.length && a[head] === b[head]) head++;
  let tail = 0;
  while (
    tail < a.length - head &&
    tail < b.length - head &&
    a[a.length - 1 - tail] === b[b.length - 1 - tail]
  )
    tail++;
  let [from, toA, toB] = [head, a.length - tail, b.length - tail];
  const hasWord = (): boolean => a.slice(from, toA).some((t) => /\S/u.test(t));
  while (!hasWord() && from > 0) from--;
  while (!hasWord() && toA < a.length) {
    toA++;
    toB++;
  }
  if (!hasWord()) return { expect: before, replace: after, exact: true };
  const expect = a.slice(from, toA).join("");
  const replace = b.slice(from, toB).join("");
  // A phrase that cuts a mark, a link or a field in two would read as other marks: the whole line goes instead.
  if (/[*_~⟦⟧\\<>[\]]/u.test(expect + replace)) return { expect: before, replace: after, exact: true };
  const at = a.slice(0, from).join("").length;
  if (countOf(before, expect) < 2) return { expect, replace, exact: true };
  const occurrence = countOf(before.slice(0, at + expect.length), expect);
  return { expect, replace, occurrence, exact: true };
}

/** One changed paragraph of a unit that holds several, by its place among them, and its edit. */
export interface ParagraphEdit {
  readonly paragraph: number;
  readonly edit: WordEdit & { readonly occurrence: number };
}

/**
 * The edits that turn each paragraph of a unit, a cell or a piece, to the words of `after`. An edit names the unit, so
 * its occurrence counts through the unit's paragraphs; and the last paragraph's goes first, since each edit is sent
 * once the one before it is written, and the words written after an edit's own paragraph change no count of its.
 */
export function paragraphEdits(before: readonly string[], after: readonly string[]): ParagraphEdit[] {
  return before
    .flatMap((was, i) => {
      const e = wordEdit(was, after[i] ?? "");
      if (e === null) return [];
      const earlier = before.slice(0, i).reduce((n, t) => n + countOf(t, e.expect), 0);
      return [{ paragraph: i, edit: { ...e, occurrence: earlier + (e.occurrence ?? 1) } }];
    })
    .reverse();
}
