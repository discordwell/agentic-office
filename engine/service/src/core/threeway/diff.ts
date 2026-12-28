// Two rows of words, and which of the one is which of the other: the heaviest row that both have in their order.

export interface Keyed {
  /** What it reads: two with one key are the same word. */
  readonly key: string;
}
/** Words [from, to) of one row in the place of which another has its [a, b). */
export interface Edit {
  readonly from: number;
  readonly to: number;
  readonly a: number;
  readonly b: number;
}
export interface Diff {
  readonly edits: readonly Edit[];
  /** By word of the first row: the word of the second that it is, or -1. */
  readonly at: Int32Array;
}

/** Above this many pairs of words the middle that differs is one edit. */
const MOST_CELLS = 6_000_000;

export function diffOf(x: readonly Keyed[], y: readonly Keyed[], weightOf: (key: string) => number): Diff {
  const at = new Int32Array(x.length).fill(-1);
  let head = 0;
  while (head < x.length && head < y.length && x[head]?.key === y[head]?.key) at[head] = head++;
  let [p, q] = [x.length, y.length];
  while (p > head && q > head && x[p - 1]?.key === y[q - 1]?.key) at[--p] = --q;
  const [n, m] = [p - head, q - head];
  if (n > 0 && m > 0 && n * m <= MOST_CELLS) {
    const w = m + 1;
    const best = new Int32Array((n + 1) * w);
    for (let i = n - 1; i >= 0; i--)
      for (let j = m - 1; j >= 0; j--) {
        const key = x[head + i]?.key ?? "";
        const skip = Math.max(best[(i + 1) * w + j] ?? 0, best[i * w + j + 1] ?? 0);
        best[i * w + j] = key === y[head + j]?.key ? Math.max(skip, (best[(i + 1) * w + j + 1] ?? 0) + weightOf(key)) : skip;
      }
    for (let i = 0, j = 0; i < n && j < m; ) {
      // As late as may be, as the words that both rows end with are paired: so one edit lies alike whatever follows it.
      if (best[i * w + j] === best[i * w + j + 1]) j++;
      else if (best[i * w + j] === best[(i + 1) * w + j]) i++;
      else at[head + i++] = head + j++;
    }
  }
  return { edits: editsOf(at, y.length), at };
}

/** The edits between the words that are paired. `length`: the second row's. */
export function editsOf(at: Int32Array, length: number): Edit[] {
  const edits: Edit[] = [];
  let [from, a] = [0, 0];
  for (let i = 0; i <= at.length; i++) {
    const j = i === at.length ? length : (at[i] ?? -1);
    if (j < 0) continue;
    if (i > from || j > a) edits.push({ from, to: i, a, b: j });
    [from, a] = [i + 1, j + 1];
  }
  return edits;
}
