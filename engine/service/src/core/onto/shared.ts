// How much of its words one line has from another, where lines were parted and made one: the words of both stretches are laid
// side by side in their order.
import type { Named } from "../wml/index.ts";
import { elementRange, textContent } from "../xml/index.ts";

const elementText = (n: Named, el: number): string => {
  const { from, to } = elementRange(n.t, el);
  return n.t.source.slice(from, to);
};
/** A word of a line, or a thing among the words. */
export interface Token {
  readonly says: string;
  readonly weight: number;
  /** The number of its line. */
  readonly line: number;
}
const THINGS: ReadonlySet<string> = new Set(["w:drawing", "w:pict", "w:object", "w:sym", "w:footnoteReference", "w:endnoteReference", "m:oMath"]);
const THING = "\uFFFC";
/** A thing is worth as much as a word of so many letters. */
const WORD = 4;
/** The words of a line and the things among them, a tab or a break between two words apart from both. */
export function tokensOf(n: Named, el: number, line: number): Token[] {
  let text = "";
  const things: string[] = [];
  for (let i = el; i <= (n.t.pair[el] ?? el); i++) {
    const name = n.name[i] ?? "";
    if (name === "w:t" || name === "w:delText") text += textContent(n.t, i);
    else if (THINGS.has(name)) {
      text += THING;
      things.push(elementText(n, i));
      i = Math.max(i, n.t.pair[i] ?? i);
    } else if ((name === "w:tab" || name === "w:br" || name === "w:cr") && n.name[n.t.parent[i] ?? -1] === "w:r") text += " ";
  }
  return (text.match(/[\p{L}\p{N}\p{M}]+|[^\s\p{L}\p{N}\p{M}]/gu) ?? []).map((says) => (says === THING ? { says: things.shift() ?? says, weight: WORD, line } : { says, weight: says.length, line }));
}
export const weightOf = (tokens: readonly Token[]): number => tokens.reduce((sum, t) => sum + t.weight, 0);

/** Above so many pairs of words the lines are paired as they are. */
const MOST = 4_000_000;
/** How many letters each line of `y` has of each of `x`, in the order of both; null where there are too many words. */
export function sharedBy(x: readonly Token[], y: readonly Token[]): Map<string, number> | null {
  if (x.length * y.length > MOST) return null;
  const width = y.length + 1;
  const best = new Float64Array((x.length + 1) * width);
  for (let i = x.length - 1; i >= 0; i--)
    for (let k = y.length - 1; k >= 0; k--) {
      const [down, right] = [best[(i + 1) * width + k] ?? 0, best[i * width + k + 1] ?? 0];
      best[i * width + k] = x[i]?.says === y[k]?.says ? Math.max(down, right, (best[(i + 1) * width + k + 1] ?? 0) + (x[i]?.weight ?? 0)) : Math.max(down, right);
    }
  const shared = new Map<string, number>();
  const add = (a: number | undefined, b: number | undefined, letters: number): void => void shared.set(`${a} ${b}`, (shared.get(`${a} ${b}`) ?? 0) + letters);
  /** Of what is left between two words that both have: a word that was parted, or two made one, letter by letter from both ends. */
  const between = (a: readonly Token[], b: readonly Token[]): void => {
    const [p, q] = [a, b].map((some) => some.flatMap(({ says, line }) => (says.startsWith("<") && says.length > 1 ? [] : [...says].map((letter) => ({ letter, line }))))) as [{ letter: string; line: number }[], { letter: string; line: number }[]];
    let head = 0;
    while (head < Math.min(p.length, q.length) && p[head]?.letter === q[head]?.letter) head++;
    let tail = 0;
    while (tail < Math.min(p.length, q.length) - head && p.at(-1 - tail)?.letter === q.at(-1 - tail)?.letter) tail++;
    if (head + tail < SOME && head + tail < Math.min(p.length, q.length)) return;
    for (let k = 0; k < head; k++) add(p[k]?.line, q[k]?.line, 1);
    for (let k = 1; k <= tail; k++) add(p.at(-k)?.line, q.at(-k)?.line, 1);
  };
  let [fromX, fromY] = [0, 0];
  for (let [i, k] = [0, 0]; i < x.length && k < y.length;) {
    const own = best[i * width + k] ?? 0;
    if (x[i]?.says === y[k]?.says && own === (best[(i + 1) * width + k + 1] ?? 0) + (x[i]?.weight ?? 0)) {
      between(x.slice(fromX, i), y.slice(fromY, k));
      add(x[i]?.line, y[k]?.line, x[i]?.weight ?? 0);
      [i, k] = [i + 1, k + 1];
      [fromX, fromY] = [i, k];
    } else if (own === (best[(i + 1) * width + k] ?? 0)) i++;
    else k++;
  }
  between(x.slice(fromX), y.slice(fromY));
  return shared;
}
/** So many letters at the edges of a stretch say that it is of another. */
const SOME = 3;

export interface Kindred {
  /**
   * Whether a line of `a` and one of `b` have words of each other: null for none. `isOf`: half the words of the shorter one,
   * and so many that the line which is the same one in both files has not got: two lines that read alike have words in
   * common though none went from one to the other.
   */
  readonly shared: (i: number, k: number) => { readonly isOf: boolean } | null;
  /** Lines of `a` that have words still which the order of all words does not find there: others were put elsewhere over them. */
  readonly passed: ReadonlySet<number>;
}
/** `own`: which line of `a` is which of `b`, by their places. */
export function kindred(x: Named, a: readonly number[], y: Named, b: readonly number[], own: ReadonlyMap<number, number>): Kindred {
  const [p, q] = [a.map((el, i) => tokensOf(x, el, i)), b.map((el, k) => tokensOf(y, el, k))];
  const shared = sharedBy(p.flat(), q.flat());
  const [loose, came] = [p.map(weightOf), q.map(weightOf)];
  const passed = new Set<number>();
  for (const [i, k] of own) {
    const stayed = sharedBy(p[i] ?? [], q[k] ?? [])?.get(`${i} ${k}`) ?? 0;
    loose[i] = (loose[i] ?? 0) - stayed;
    came[k] = (came[k] ?? 0) - stayed;
    if (2 * (shared?.get(`${i} ${k}`) ?? 0) < stayed) passed.add(i);
  }
  return {
    shared: (i, k) => {
      const has = shared?.get(`${i} ${k}`) ?? 0;
      return has === 0 ? null : { isOf: 2 * Math.min(has, loose[i] ?? 0, came[k] ?? 0) >= Math.min(weightOf(p[i] ?? []), weightOf(q[k] ?? [])) };
    },
    passed,
  };
}
