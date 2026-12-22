// Which of like words are the new ones (diff.ts). Of "a b" typed as "a x b" the new words are " x" or "x ": the text
// alone cannot tell, and beside a change of look it matters, as the space kept has the look of one side and the new
// words that of the other. Here the looks tell.
import type { Token } from "./diff.ts";

type Pair = [number, number];

/** What the looks say of a pairing, each true where it is the worse for it. */
export interface Fit {
  /** The document's token does not look as the one kept for it. */
  readonly unlike: (doc: Token, given: Token) => boolean;
  /**
   * New words from `first` on, put before the document's token `next` (undefined: at its end), do not stand right
   * beside the words they look as, though these are the nearest on one side.
   */
  readonly apart: (next: Token | undefined, first: Token) => boolean;
}

/** How many of the pairs before pair k go past the `added` words there, for the pairing the looks fit best. */
function slideAt(
  pairs: readonly Pair[],
  k: number,
  added: number,
  a: readonly Token[],
  b: readonly Token[],
  fit: Fit,
): number {
  const at = (x: number): Pair => pairs[x] ?? [-1, -1];
  const cost = (test: (doc: Token, given: Token) => boolean, i: number, j: number): number => {
    const [doc, given] = [a[i], b[j]];
    return doc !== undefined && given !== undefined && test(doc, given) ? 1 : 0;
  };
  const place = (i: number, j: number): number => {
    const first = b[j + 1];
    return first !== undefined && fit.apart(a[i + 1], first) ? 1 : 0;
  };
  const [li, lj] = at(k - 1);
  const stays = place(li, lj);
  let [best, most, kept] = [0, 0, 0];
  for (let t = 1; t <= k; t++) {
    const [[i, j], [pi, pj]] = [at(k - t), at(k - t - 1)];
    // Words are added in one place alone: no other change stands where these would go.
    if (pi !== i - 1 || pj !== j - 1 || b[j]?.text !== b[j + added]?.text) break;
    kept += cost(fit.unlike, i, j) - cost(fit.unlike, i, j + added);
    const gain = kept + stays - place(pi, pj);
    if (gain > most) [best, most] = [t, gain];
  }
  return best;
}

/**
 * The pairs with each run of words the replacement adds put where the looks fit best; `slid` holds, for each whose
 * place that changed, the pair after it. `whole`: whether pairs keep only whole words.
 */
export function addedFitted(
  pairs: readonly Pair[],
  a: readonly Token[],
  b: readonly Token[],
  fit: Fit,
  whole: (pairs: readonly Pair[]) => boolean,
): { readonly pairs: readonly Pair[]; readonly slid: ReadonlySet<number> } {
  let out = pairs;
  const slid = new Set<number>();
  for (let k = 1; k <= pairs.length; k++) {
    const [ni, nj] = out[k] ?? [a.length, b.length];
    const [pi, pj] = out[k - 1] ?? [-1, -1];
    const added = nj - pj - 1;
    if (ni !== pi + 1 || added <= 0) continue;
    const by = slideAt(out, k, added, a, b, fit);
    const next = out.map(([i, j], x): Pair => (x < k && x >= k - by ? [i, j + added] : [i, j]));
    if (by === 0 || !whole(next)) continue;
    out = next;
    slid.add(k - by);
  }
  return { pairs: out, slid };
}
