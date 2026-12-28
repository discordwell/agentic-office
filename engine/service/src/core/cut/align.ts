// The children of an element before and after a change, paired in order: those that stayed the same, those that are the
// same with other content, and those that came or went.
import { attr, type Named } from "../wml/index.ts";
import { elementRange, textContent } from "../xml/index.ts";

export interface Pair {
  /** The element before, null for one that came; and after, null for one that went. */
  readonly was: number | null;
  readonly now: number | null;
  readonly same: boolean;
}

export const markupOf = (n: Named, el: number): string => {
  const { from, to } = elementRange(n.t, el);
  return n.t.source.slice(from, to);
};

/** An element's words, those a tracked change takes out among them. */
export function wordsOf(n: Named, el: number): string {
  const out: string[] = [];
  for (let i = el; i <= (n.t.pair[el] ?? el); i++) if (n.name[i] === "w:t" || n.name[i] === "w:delText") out.push(textContent(n.t, i));
  return out.join("");
}

/** How alike two texts are, from 0 to 1: the words both have, counted twice, among all. */
export function alike(a: string, b: string): number {
  if (a === b) return 1;
  const [x, y] = [a, b].map((t) => t.toLowerCase().match(/[\p{L}\p{N}\p{M}]+/gu) ?? []);
  if (x === undefined || y === undefined || x.length + y.length === 0) return 0;
  const left = new Map<string, number>();
  for (const w of x) left.set(w, (left.get(w) ?? 0) + 1);
  let both = 0;
  for (const w of y) {
    const n = left.get(w) ?? 0;
    if (n > 0) both++;
    left.set(w, n - 1);
  }
  return (2 * both) / (x.length + y.length);
}

/** What it costs that an element came or went; one with other content costs less than both. */
const GONE = 0.5;
/** Above so many pairs those between the ends that are the same are taken in order. */
const MOST = 1_000_000;

export function aligned(c: Named, was: readonly number[], j: Named, now: readonly number[]): Pair[] {
  const [x, y] = [was.map((el) => markupOf(c, el)), now.map((el) => markupOf(j, el))];
  let head = 0;
  while (head < Math.min(x.length, y.length) && x[head] === y[head]) head++;
  let tail = 0;
  while (tail < Math.min(x.length, y.length) - head && x[x.length - 1 - tail] === y[y.length - 1 - tail]) tail++;
  const ends = (k: number, i: number): Pair => ({ was: was[k] ?? null, now: now[i] ?? null, same: true });
  const [a, b] = [was.slice(head, was.length - tail), now.slice(head, now.length - tail)];
  return [
    ...Array.from({ length: head }, (_, k) => ends(k, k)),
    ...between(c, a, x.slice(head), j, b, y.slice(head)),
    ...Array.from({ length: tail }, (_, k) => ends(was.length - tail + k, now.length - tail + k)),
  ];
}

/** As `aligned`, of elements that have nothing beside them. */
export const alignedAlone = (c: Named, was: readonly number[], j: Named, now: readonly number[]): Pair[] =>
  between(c, was, was.map((el) => markupOf(c, el)), j, now, now.map((el) => markupOf(j, el)));

function between(c: Named, a: readonly number[], x: readonly string[], j: Named, b: readonly number[], y: readonly string[]): Pair[] {
  const pair = (i: number, k: number): Pair => ({ was: a[i] ?? null, now: b[k] ?? null, same: x[i] === y[k] });
  if (a.length * b.length > MOST) return Array.from({ length: Math.max(a.length, b.length) }, (_, k) => pair(k, k));
  const [words, news] = [a.map((el) => wordsOf(c, el)), b.map((el) => wordsOf(j, el))];
  const idOf = (n: Named, el: number): string => attr(n, el, "w14", "paraId") ?? "";
  const cost = (i: number, k: number): number => {
    const [p, q] = [a[i] ?? -1, b[k] ?? -1];
    if (x[i] === y[k]) return 0;
    if (c.name[p] !== j.name[q]) return Number.POSITIVE_INFINITY;
    if (idOf(c, p) !== "" && idOf(c, p) === idOf(j, q)) return 0.05;
    const [one, other] = [words[i] ?? "", news[k] ?? ""];
    if (one === "" && other === "") return 0.4;
    return 1 - 0.9 * alike(one, other);
  };
  const table = Array.from({ length: a.length + 1 }, () => new Float64Array(b.length + 1));
  const at = (i: number, k: number): number => table[i]?.[k] ?? 0;
  const costs = a.map((_, i) => b.map((_x, k) => cost(i, k)));
  for (let i = a.length; i >= 0; i--)
    for (let k = b.length; k >= 0; k--) {
      if (i === a.length && k === b.length) continue;
      const both = i < a.length && k < b.length ? at(i + 1, k + 1) + (costs[i]?.[k] ?? 0) : Number.POSITIVE_INFINITY;
      const went = i < a.length ? at(i + 1, k) + GONE : Number.POSITIVE_INFINITY;
      const came = k < b.length ? at(i, k + 1) + GONE : Number.POSITIVE_INFINITY;
      (table[i] as Float64Array)[k] = Math.min(both, went, came);
    }
  const out: Pair[] = [];
  for (let [i, k] = [0, 0]; i < a.length || k < b.length;) {
    if (i < a.length && k < b.length && at(i, k) === at(i + 1, k + 1) + (costs[i]?.[k] ?? 0)) out.push(pair(i++, k++));
    else if (i < a.length && at(i, k) === at(i + 1, k) + GONE) out.push({ was: a[i++] ?? null, now: null, same: false });
    else out.push({ was: null, now: b[k++] ?? null, same: false });
  }
  return out;
}

