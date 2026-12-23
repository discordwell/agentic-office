// Which part of the old file each of the new one's is, paragraph for paragraph or slide for slide: by its words, then
// by its words anywhere, then by its place between two that are known.
import { align, type Item } from "../../core/compare/align.ts";

export interface Pairs<T> {
  /** Each old one still there, with the one it is now. */
  readonly to: ReadonlyMap<T, T>;
  /** The old ones that nothing stands in place of. */
  readonly cut: ReadonlySet<T>;
  /** The new file's that stand in place of none. */
  readonly fresh: readonly T[];
}

const itemsOf = (words: readonly string[]): Item[] =>
  words.map((text, index) => ({ index, anchor: null, cls: "text", nested: false, text, key: text, row: -1, column: -1 }));

/** Those with the same words that stand in another place now. */
function moved<T>(cut: readonly T[], fresh: readonly T[], words: (x: T) => string): [T, T][] {
  const news = Map.groupBy(fresh, words);
  return cut.flatMap((o): [T, T][] => {
    const n = news.get(words(o))?.shift();
    return n === undefined ? [] : [[o, n]];
  });
}

/** Of old ones and new ones that nothing has told yet, those that are one, changed, wherever they stand. */
export type Alike<T> = (olds: readonly T[], news: readonly T[]) => readonly (readonly [T, T])[];

export function paired<T>(a: readonly T[], b: readonly T[], words: (x: T) => string, alike: Alike<T> = () => []): Pairs<T> {
  const pairs = align(itemsOf(a.map(words)), itemsOf(b.map(words)), false);
  const to = new Map([...pairs].map(([i, j]) => [a[i] as T, b[j] as T] as const));
  const known = new Set(pairs.values());
  for (const [o, n] of moved(a.filter((x) => !to.has(x)), b.filter((_, j) => !known.has(j)), words)) to.set(o, n);
  const told = new Set(to.values());
  for (const [o, n] of alike(a.filter((x) => !to.has(x)), b.filter((x) => !told.has(x)))) to.set(o, n);
  const taken = new Set(to.values());
  const cut = new Set<T>();
  const fresh: T[] = [];
  let next = 0;
  const between = (olds: readonly T[], until: number): void => {
    const news = b.slice(next, until).filter((x) => !taken.has(x));
    // Where fewer stand than stood, those that do are some of the old ones written anew; which, nobody can tell.
    const replaced = news.length >= olds.length;
    olds.forEach((o, k) => {
      const n = replaced ? news[k] : undefined;
      if (n === undefined) cut.add(o);
      else to.set(o, n);
    });
    if (replaced) fresh.push(...news.slice(olds.length));
  };
  let olds: T[] = [];
  a.forEach((o, i) => {
    const j = pairs.get(i);
    if (j === undefined) {
      if (!to.has(o)) olds.push(o);
      return;
    }
    if (j < next) return;
    between(olds, j);
    olds = [];
    next = j + 1;
  });
  between(olds, b.length);
  return { to, cut, fresh };
}
