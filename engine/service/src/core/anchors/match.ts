// Which units of a file another program saved are those of the version ao last knew, by their stored names (named.ts):
// each by its id and its words, since a program can number its ids anew; then by its words in their place, by its id
// alone, and last, among what is left between two found so, by its words alone in their order, as a blank line under a
// line that changed.
import type { AnchorId, AnyAnchorEntry } from "@agentic-office/types";

/** The length of each part of a stored name: its words, its words in their place, and its id where it has one. */
export const PART = 7;

const wordsOf = (name: string): string => name.slice(0, PART);
const idOf = (name: string): string => name.slice(2 * PART);
const bothOf = (name: string): string => (idOf(name) === "" ? "" : wordsOf(name) + idOf(name));
const placedOf = (name: string): string => name.slice(0, 2 * PART);

/** The units of `names`, each with the index of what it was in `had` once found, no two the same. */
class Matching {
  readonly found: (number | undefined)[];
  readonly #names: readonly string[];
  readonly #had: readonly string[];
  readonly #taken = new Set<number>();

  constructor(names: readonly string[], had: readonly string[]) {
    this.#names = names;
    this.#had = had;
    this.found = names.map(() => undefined);
  }

  #take(unit: number, was: number | undefined): void {
    if (was === undefined || this.found[unit] !== undefined || this.#taken.has(was)) return;
    this.found[unit] = was;
    this.#taken.add(was);
  }

  /** Those whose name has this part in common with one of before. */
  by(part: (name: string) => string): this {
    const was = new Map(this.#had.map((name, k) => [part(name), k] as const));
    this.#names.forEach((name, i) => {
      if (part(name) !== "") this.#take(i, was.get(part(name)));
    });
    return this;
  }

  /** Those between two found, by their words, in their order. */
  between(): this {
    for (let i = 0; i < this.#names.length; i++) {
      if (this.found[i] !== undefined) continue;
      let to = i;
      while (to < this.#names.length && this.found[to] === undefined) to++;
      const left = this.#left((this.found[i - 1] ?? -1) + 1, this.found[to] ?? this.#had.length);
      for (; i < to; i++) this.#take(i, left.get(wordsOf(this.#names[i] ?? ""))?.shift());
    }
    return this;
  }

  /** What no unit was found for from one index to another, by its words. */
  #left(from: number, to: number): Map<string, number[]> {
    const left = new Map<string, number[]>();
    for (let k = from; k < to; k++) {
      if (this.#taken.has(k)) continue;
      const words = wordsOf(this.#had[k] ?? "");
      const alike = left.get(words);
      if (alike === undefined) left.set(words, [k]);
      else alike.push(k);
    }
    return left;
  }
}

/** The anchor each unit, by its stored name, had among `entries`, or undefined. */
export function matched(
  names: readonly string[],
  entries: readonly AnyAnchorEntry[],
): (AnchorId | undefined)[] {
  if (entries.length === 0) return names.map(() => undefined);
  const had = entries.map((e) => e.name ?? "");
  const { found } = new Matching(names, had).by(bothOf).by(placedOf).by(idOf).between();
  return found.map((k) => (k === undefined ? undefined : entries[k]?.anchor));
}
