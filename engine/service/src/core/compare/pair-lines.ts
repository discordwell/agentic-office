// Which line of one file is which of the other: first those that read the same and have the same id, or read as no
// other does, then between two found so what is left, by its words, and last what stands elsewhere now. Neither file is
// the older one here, so the pairs are the same whichever is asked about first.


/** What the pairing reads of a line. */
export type UnitKind = "text" | "table" | "row" | "object" | "pages";
export interface Item {
  readonly at: number;
  readonly kind: UnitKind;
  /** What it reads: a row's cells, a table's rows, an object by what it is. */
  readonly words: string;
  /** Its markup as the file has it: two lines with one are the same line, if any two are. */
  readonly markup: string;
  /** The table a row is of, by its place among the lines; -1 for every other line. */
  readonly of: number;
  /** Word's id of its paragraph or row. */
  readonly id: string | null;
  /** What it read before the tracked changes that only one of the files has, "" for nothing; null where none has any. */
  readonly before: string | null;
  /** The fields of a form that it holds, by their names in the file, which tell a line whatever somebody filled in. */
  readonly fields?: string | null;
  /** It is no line of the other file, whatever it reads. */
  readonly alone?: true;
};
export interface Paired {
  /** The line of `b` that each paired one of `a` is, by their places. */
  readonly of: ReadonlyMap<number, number>;
  /** Those of `a` that stand elsewhere in `b` among the lines that kept their order. */
  readonly moved: ReadonlySet<number>;
}

/** Below this share of words in common, two lines between the same neighbours are two lines and not one changed. */
const ALIKE = 0.4;
/** Above this many pairs of lines between two found, only lines near each other's place are looked at. */
const MOST_CELLS = 40_000;
/** A line more has this weight, beside its letters, where some keep their order and others are said to have moved. */
const LINE = 5;
const KNOWN = 1e6;
/** A line that moved is told by its words where it has this many letters, or by its id. */
const TELLING = 12;

const readsAlone = (x: Item): string | null => (x.words === "" ? null : `${x.kind} ${x.words}`);

const OWN = String.raw`\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Thai}\p{Script=Lao}\p{Script=Khmer}\p{Script=Myanmar}`;
/**
 * A word; each sign of a script that sets no space between them; an object's token, but for a field that shows some
 * words, as an entry of a list of contents: those are the line's.
 */
const WORD = new RegExp(String.raw`[${OWN}]|(?:(?![${OWN}])[\p{L}\p{N}])+|⟦[^⟧"]*⟧`, "gu");
interface Bag {
  readonly words: ReadonlyMap<string, number>;
  readonly size: number;
}
/** A box that somebody ticked is the box it was, and says less of its line than the words beside it. */
const TICK = /⟦check box [^⟧"]*⟧/gu;
function bagOf(text: string): Bag {
  const words = new Map<string, number>();
  let size = 0;
  for (const [w] of text.replace(TICK, "⟦☐⟧").matchAll(WORD)) {
    words.set(w, (words.get(w) ?? 0) + 1);
    size += w.length;
  }
  return { words, size };
}
/** The share of their letters in words that two lines have in common: 1 for the same words in any order. */
function likeness(x: Bag, y: Bag): number {
  if (x.size === 0 || y.size === 0) return x.size === y.size ? 1 : 0;
  let common = 0;
  for (const [w, n] of x.words) common += Math.min(n, y.words.get(w) ?? 0) * w.length;
  return (2 * common) / (x.size + y.size);
}

/** Of pairs in the order of their first, those in the order of their second too that weigh the most together. */
export function heaviest(pairs: readonly (readonly [number, number])[], weight: (pair: readonly [number, number]) => number): (readonly [number, number])[] {
  const order = [...new Set(pairs.map(([, j]) => j))].sort((x, y) => x - y);
  const rank = new Map(order.map((j, k) => [j, k + 1] as const));
  // The best chain that ends at or before each rank, kept in a tree of prefixes.
  const best: { sum: number; k: number }[] = Array.from({ length: order.length + 1 }, () => ({ sum: 0, k: -1 }));
  const from: number[] = [];
  let top = { sum: 0, k: -1 };
  pairs.forEach((pair, k) => {
    const r = rank.get(pair[1]) ?? 0;
    let before = { sum: 0, k: -1 };
    for (let i = r - 1; i > 0; i -= i & -i) if ((best[i]?.sum ?? 0) > before.sum) before = best[i] ?? before;
    from[k] = before.k;
    const mine = { sum: before.sum + weight(pair), k };
    for (let i = r; i <= order.length; i += i & -i) if ((best[i]?.sum ?? 0) < mine.sum) best[i] = mine;
    if (mine.sum > top.sum) top = mine;
  });
  const out: (readonly [number, number])[] = [];
  for (let k = top.k; k >= 0; k = from[k] ?? -1) out.push(pairs[k] as readonly [number, number]);
  return out.reverse();
}

/** Whether tracked changes put in the whole of a line whose words another file's line is not. */
const allNew = (x: Item, other: Item): boolean => x.before === "" && x.words !== "" && other.words !== "";

class Pairing {
  readonly of = new Map<number, number>();
  readonly #back = new Map<number, number>();
  readonly moved = new Set<number>();
  readonly #a: readonly Item[];
  readonly #b: readonly Item[];
  readonly #bags = new Map<Item, Bag>();

  readonly #known: ReadonlyMap<number, number>;
  /** Both files name their lines by the same ids, so that one with another id is another line. */
  readonly #named: boolean;

  constructor(a: readonly Item[], b: readonly Item[], known: readonly (readonly [number, number])[]) {
    this.#a = a;
    this.#b = b;
    this.#known = new Map(known);
    const ids = (some: readonly Item[]): Set<string> => new Set(some.flatMap((x) => x.id ?? []));
    const [p, q] = [ids(a), ids(b)];
    this.#named = [...p].filter((id) => q.has(id)).length * 2 > Math.min(p.size, q.size);
  }

  pair(x: Item, y: Item): void {
    this.of.set(x.at, y.at);
    this.#back.set(y.at, x.at);
  }
  readonly #freeA = (x: Item): boolean => !this.of.has(x.at);
  readonly #freeB = (y: Item): boolean => !this.#back.has(y.at);
  /** Whether one line can be the other: of one kind, and a row in the table that its own is, once that is known. */
  #fits(x: Item, y: Item): boolean {
    return x.alone !== true && y.alone !== true && x.kind === y.kind && x.of < 0 === y.of < 0;
  }
  #bag(x: Item): Bag {
    const had = this.#bags.get(x);
    if (had !== undefined) return had;
    const made = bagOf(x.words);
    this.#bags.set(x, made);
    return made;
  }
  /** From 0, for no word in common, to 1 for the same words, and more for the same markup. */
  #alike = (x: Item, y: Item): number =>
    x.words !== y.words ? likeness(this.#bag(x), this.#bag(y)) : x.markup === y.markup ? 1.25 : 1;

  /** The free lines that `key` names alone on both sides. */
  #alone(xs: readonly Item[], ys: readonly Item[], key: (x: Item) => string | null): (readonly [Item, Item])[] {
    const by = (some: readonly Item[]): Map<string, Item | null> => {
      const out = new Map<string, Item | null>();
      for (const x of some) {
        const k = key(x);
        if (k !== null) out.set(k, out.has(k) ? null : x);
      }
      return out;
    };
    const there = by(ys);
    return [...by(xs)].flatMap(([k, x]) => {
      const y = there.get(k);
      return x === null || y === null || y === undefined || !this.#fits(x, y) ? [] : [[x, y] as const];
    });
  }

  /** Tables that somebody took a row out of, or put one in: each with the one that it has the most fields in common with. */
  #byFields(xs: readonly Item[], ys: readonly Item[]): (readonly [Item, Item])[] {
    const names = (x: Item): string[] => (x.kind === "table" && x.fields ? x.fields.split("|") : []);
    const there = ys.filter((y) => names(y).length > 0);
    if (there.length === 0) return [];
    const all = xs.flatMap((x) => {
      const own = new Set(names(x));
      return own.size === 0 ? [] : there.map((y) => [x, y, names(y).filter((name) => own.has(name)).length] as const).filter(([, , n]) => n > 0);
    });
    const out = new Map<Item, Item>();
    for (const [x, y] of all.sort((p, q) => q[2] - p[2])) if (!out.has(x) && ![...out.values()].includes(y) && this.#fits(x, y)) out.set(x, y);
    return [...out];
  }

  /** Lines of one container in both files, in their order. */
  within(xs: readonly Item[], ys: readonly Item[]): void {
    const [a, b] = [xs.filter(this.#freeA), ys.filter(this.#freeB)];
    // Most of two files is the same: what both begin and end with is paired as it stands.
    if (this.#known.size === 0) {
      let [head, tail] = [0, 0];
      const same = (x: Item | undefined, y: Item | undefined): boolean =>
        x !== undefined && y !== undefined && x.markup !== "" && x.markup === y.markup && x.words === y.words && x.id === y.id && this.#fits(x, y);
      while (same(a[head], b[head])) head++;
      while (tail < Math.min(a.length, b.length) - head && same(a.at(-1 - tail), b.at(-1 - tail))) tail++;
      // One line more on each side of what is left, so that a line that reads alike is told by where it stands.
      for (let k = 0; k < head - 1; k++) this.pair(a[k] as Item, b[k] as Item);
      for (let k = 0; k < tail - 1; k++) this.pair(a.at(-1 - k) as Item, b.at(-1 - k) as Item);
      a.splice(0, Math.max(0, head - 1));
      b.splice(0, Math.max(0, head - 1));
      if (tail > 1) {
        a.splice(1 - tail);
        b.splice(1 - tail);
      }
    }
    const there = new Set(b);
    const found = new Map<Item, Item>();
    for (const x of a) {
      const y = this.#b[this.#known.get(x.at) ?? -1];
      if (y !== undefined && there.has(y)) found.set(x, y);
    }
    const take = (pairs: readonly (readonly [Item, Item])[]): void => {
      const taken = new Set(found.values());
      for (const [x, y] of pairs) if (!found.has(x) && !taken.has(y)) found.set(x, y);
    };
    const by = (key: (x: Item) => string | null, fits: (x: Item, y: Item) => boolean = () => true): void => {
      const seen = new Set(found.values());
      take(this.#alone(a.filter((x) => !found.has(x)), b.filter((y) => !seen.has(y)), key).filter(([x, y]) => fits(x, y)));
    };
    by((x) => (x.id === null ? null : `${x.id} ${x.words}`));
    by((x) => (x.fields ? `${x.kind} ${x.fields}` : null));
    take(this.#byFields(a.filter((x) => !found.has(x)), b.filter((y) => ![...found.values()].includes(y))));
    by(readsAlone);
    by((x) => x.before || null);
    // An id alone tells a line whose words changed: but a program can give one to another line.
    by((x) => x.id, (x, y) => this.#alike(x, y) >= ALIKE / 2 || x.words === "" || y.words === "");
    const pairs = [...found].map(([x, y]) => [x.at, y.at] as const).sort((p, q) => p[0] - q[0]);
    const chain = heaviest(pairs, ([i]) => (this.#known.has(i) ? KNOWN : 0) + LINE + (this.#a[i] as Item).words.length);
    for (const [i, j] of chain) this.pair(this.#a[i] as Item, this.#b[j] as Item);
    const kept = new Set(chain.map(([i]) => i));
    const away = [...found].filter(([x]) => !kept.has(x.at));
    const [notHere, notThere] = [new Set(away.filter(([x]) => this.#tells(x)).map(([x]) => x)), new Set(away.filter(([x]) => this.#tells(x)).map(([, y]) => y))];
    let [i, j] = [0, 0];
    for (const [p, q] of [...chain, [Number.POSITIVE_INFINITY, Number.POSITIVE_INFINITY] as const]) {
      const gapA: Item[] = [];
      const gapB: Item[] = [];
      for (; i < a.length && (a[i] as Item).at < p; i++) if (!notHere.has(a[i] as Item)) gapA.push(a[i] as Item);
      for (; j < b.length && (b[j] as Item).at < q; j++) if (!notThere.has(b[j] as Item)) gapB.push(b[j] as Item);
      i++;
      j++;
      this.#gap(gapA, gapB);
    }
    for (const [x, y] of away)
      if (this.#freeA(x) && this.#freeB(y) && this.#tells(x)) {
        this.pair(x, y);
        this.moved.add(x.at);
      }
  }
  /** Whether a line that stands elsewhere is known to be the same one. */
  #tells = (x: Item): boolean => this.#known.has(x.at) || x.kind === "table" || x.words.length >= TELLING || x.id !== null || Boolean(x.fields);

  /** What is left between two lines found, all of one container. */
  #gap(xs: Item[], ys: Item[]): void {
    const trim = (key: "markup" | "words"): void => {
      const same = (x: Item | undefined, y: Item | undefined): boolean =>
        x !== undefined && y !== undefined && x[key] === y[key] && this.#fits(x, y);
      while (same(xs[0], ys[0])) this.pair(xs.shift() as Item, ys.shift() as Item);
      while (same(xs.at(-1), ys.at(-1))) this.pair(xs.pop() as Item, ys.pop() as Item);
    };
    trim("markup");
    // Of lines that read alike, in as many as there were, each is the one in its place.
    if ((xs.length === ys.length && xs.every((x, k) => x.words === ys[k]?.words)) || xs.length * ys.length > MOST_CELLS) trim("words");
    if (xs.length === 0 || ys.length === 0) return;
    // Lines like which there is no other between the same two.
    const alone = this.#alone(xs, ys, readsAlone);
    if (alone.length > 0) {
      const chain = heaviest(alone.map(([x, y]) => [x.at, y.at] as const).sort((p, q) => p[0] - q[0]), ([k]) => LINE + (this.#a[k] as Item).words.length);
      let [i, j] = [0, 0];
      for (const [p, q] of [...chain, [Number.POSITIVE_INFINITY, Number.POSITIVE_INFINITY] as const]) {
        const [toA, toB] = [xs.findIndex((x) => x.at >= p), ys.findIndex((y) => y.at >= q)];
        const [endA, endB] = [toA < 0 ? xs.length : toA, toB < 0 ? ys.length : toB];
        if (Number.isFinite(p)) this.pair(this.#a[p] as Item, this.#b[q] as Item);
        this.#gap(xs.slice(i, endA), ys.slice(j, endB));
        [i, j] = [endA + 1, endB + 1];
      }
      return;
    }
    this.#byWords(xs, ys);
    let [i, j] = [0, 0];
    for (const x of [...xs.filter((o) => !this.#freeA(o)), null]) {
      const to = x === null ? ys.length : ys.findIndex((y) => y.at === this.of.get(x.at));
      this.#leftOver(xs.slice(i, x === null ? undefined : xs.indexOf(x)), ys.slice(j, to));
      [i, j] = [x === null ? xs.length : xs.indexOf(x) + 1, to + 1];
    }
  }

  /** Whether a line of text can be the one in its place with other words; `of`: so many stand there, one under another. */
  #isAnew(x: Item, y: Item, of: number): boolean {
    if ((this.#named && x.id !== y.id) || allNew(x, y) || allNew(y, x)) return false;
    // Of several, one that has words where the other has none is another line.
    return of === 1 || (x.words === "") === (y.words === "");
  }
  /** As many lines of one kind left at one place as there were are the same lines, their words written anew. */
  #leftOver(xs: readonly Item[], ys: readonly Item[]): void {
    for (const kind of ["table", "row", "object", "pages", "text"] as const) {
      const [p, q] = [xs.filter((x) => x.kind === kind), ys.filter((y) => y.kind === kind)];
      const [x, y] = [p[0], q[0]];
      if (x === undefined || y === undefined || p.length !== q.length) continue;
      if (kind === "text" && !p.every((a, k) => this.#isAnew(a, q[k] as Item, p.length))) continue;
      p.forEach((a, k) => {
        const b = q[k];
        if (b !== undefined && this.#fits(a, b) && this.#inOrder(xs, a, b)) this.pair(a, b);
      });
    }
  }
  #inOrder(xs: readonly Item[], x: Item, y: Item): boolean {
    return xs.every((o) => {
      const j = this.of.get(o.at);
      return j === undefined || o.at < x.at === j < y.at;
    });
  }

  /** The pairs in order whose words are the most alike in all; in a long stretch, of lines near the same place. */
  #byWords(xs: readonly Item[], ys: readonly Item[]): void {
    const [p, q] = [xs.length, ys.length];
    const reach = p * q <= MOST_CELLS ? Number.POSITIVE_INFINITY : Math.max(8, Math.floor(MOST_CELLS / p / 2));
    const w = q + 1;
    const sums = new Float64Array((p + 1) * w);
    const like = new Float64Array(p * q);
    for (let i = p - 1; i >= 0; i--)
      for (let j = q - 1; j >= 0; j--) {
        const [x, y] = [xs[i] as Item, ys[j] as Item];
        const near = Math.abs(j - (i * q) / p) <= reach;
        const s = near && this.#fits(x, y) ? this.#alike(x, y) : 0;
        // Of two ways to pair as many, the one that leaves a line changed where it stood.
        const l = s >= ALIKE ? s : near && this.#fits(x, y) ? 0.001 : 0;
        like[i * q + j] = l;
        const skip = Math.max(sums[(i + 1) * w + j] ?? 0, sums[i * w + j + 1] ?? 0);
        sums[i * w + j] = l > 0 ? Math.max(skip, (sums[(i + 1) * w + j + 1] ?? 0) + l) : skip;
      }
    for (let i = 0, j = 0; i < p && j < q;) {
      const s = like[i * q + j] ?? 0;
      if (s > 0 && sums[i * w + j] === (sums[(i + 1) * w + j + 1] ?? 0) + s) {
        if (s >= ALIKE) this.pair(xs[i] as Item, ys[j] as Item);
        i++;
        j++;
      }
      else if (sums[i * w + j] === sums[(i + 1) * w + j]) i++;
      else j++;
    }
  }

  /** Lines gone from one place that read as one new at another, table or no table. */
  elsewhere(): void {
    const [xs, ys] = [this.#a.filter(this.#freeA), this.#b.filter(this.#freeB)];
    for (const [x, y] of this.#alone(xs, ys, (x) => (x.words.length < TELLING ? null : `${x.kind} ${x.words}`))) {
      this.pair(x, y);
      this.moved.add(x.at);
    }
  }
}

/** `known`: lines that are one, whatever they read. */
export function pairLines(a: readonly Item[], b: readonly Item[], known: readonly (readonly [number, number])[] = []): Paired {
  const p = new Pairing(a, b, known);
  p.within(a.filter((x) => x.of < 0), b.filter((y) => y.of < 0));
  const rowsOf = (some: readonly Item[]): Map<number, Item[]> => {
    const out = new Map<number, Item[]>();
    for (const x of some) if (x.of >= 0) (out.get(x.of) ?? out.set(x.of, []).get(x.of))?.push(x);
    return out;
  };
  const [ra, rb] = [rowsOf(a), rowsOf(b)];
  for (const [table, rows] of ra) p.within(rows, rb.get(p.of.get(table) ?? -1) ?? []);
  p.elsewhere();
  return { of: p.of, moved: p.moved };
}
