// One axis of a sheet in three versions made into one: the lines of `now`, with those `theirs` took out gone, those it
// put in at their places, and a list it sorted in its order. A line is the same in the three by what base/book-pairs found.
import type { AxisMap, Reordered } from "../book-pairs/index.ts";

export interface LineAsk {
  /** From the file both come from to each side. */
  readonly theirs: AxisMap;
  readonly now: AxisMap;
  /** The last line that holds something. */
  readonly theirsEnd: number;
  readonly nowEnd: number;
  readonly fillsTheirs: (n: number) => boolean;
  readonly fillsNow: (n: number) => boolean;
  /** What of `theirs` is to come over: a line of it that is new or was blank, a base line that is gone there, a run in its order. */
  readonly wantsNew: (theirs: number) => boolean;
  readonly wantsGone: (base: number) => boolean;
  readonly wantsOrder: (r: Reordered) => boolean;
  /** The last base lines, which `theirs` took out from under the others. */
  readonly goneLast: readonly number[];
  /** The last base lines that `now` took out from under the others. */
  readonly goneLastNow: readonly number[];
  /** The last base lines that `now` took out and `theirs` typed on. */
  readonly backNow: readonly number[];
  /** Whether a side typed something on a base line. */
  readonly typedNow: (base: number) => boolean;
  readonly typedTheirs: (base: number) => boolean;
  /** Whether a line new in `theirs` holds what one new in `now` does. */
  readonly alike: (theirs: number, now: number) => boolean;
  /** What a line of each side holds, to know it by wherever it stands; "" for one that holds too little. */
  readonly wordTheirs: (n: number) => string;
  readonly wordNow: (n: number) => string;
  /** Whether a line new on a side adds up those right before it, as a total under a list does. */
  readonly isTotalTheirs: (n: number) => boolean;
  readonly isTotalNow: (n: number) => boolean;
  readonly prefer: "now" | "theirs";
}

export type LineClash =
  /** One side took the line out and the other typed on it: it stands. */
  | { readonly kind: "gone"; readonly base: number; readonly by: "theirs" | "now" }
  /** Both put the same lines in another order. */
  | { readonly kind: "order"; readonly run: Reordered };

export interface MergedLines {
  /** Lines of `now` to take out, from the last up. */
  readonly deletes: readonly { readonly first: number; readonly last: number }[];
  /** Runs to put in another order, once those are out: `order[k]` is the line that comes to `top + k`. */
  readonly orders: readonly { readonly top: number; readonly order: readonly number[] }[];
  /** Lines to put in before `at`, once the rest is in its order, from the last up. */
  readonly inserts: readonly { readonly at: number; readonly count: number }[];
  /** Where a line of a side is in the file made; null where it is not in it. */
  readonly ofTheirs: (n: number) => number | null;
  readonly ofNow: (n: number) => number | null;
  /** The lines of `theirs` whose every cell is to be written: they are new, or were taken out in `now` and stand. */
  readonly fresh: ReadonlySet<number>;
  readonly clashes: readonly LineClash[];
}

interface Node {
  readonly now: number | null;
  theirs: number | null;
  before: Node | null;
  after: Node | null;
}

function put(after: Node, n: Node): void {
  n.before = after;
  n.after = after.after;
  if (after.after !== null) after.after.before = n;
  after.after = n;
}
function drop(n: Node): void {
  if (n.before !== null) n.before.after = n.after;
  if (n.after !== null) n.after.before = n.before;
}

const LAST = 1_048_576;

/** Whether `theirs` moved no line, so that `now` keeps all of its own as they stand. */
const isStill = (a: LineAsk): boolean => a.theirs.same && (a.now.same || a.theirsEnd === 0);

export function mergeLines(a: LineAsk): MergedLines {
  // One of them goes as a line where `now` has others under it, and else as cells that are emptied.
  const goneLast = a.goneLast.filter((base) => (a.now.to(base) ?? a.nowEnd) < a.nowEnd && a.wantsGone(base));
  if (isStill(a) && a.now.same && a.theirsEnd <= a.nowEnd && goneLast.length + a.backNow.length === 0 && (a.goneLastNow.length === 0 || a.theirsEnd <= Math.min(...a.goneLastNow))) {
    // The most met case by far: no line went anywhere on either side; one typed under both lists is told apart below.
    const news: number[] = [];
    for (let n = 1; n <= a.theirsEnd; n++) if (a.wantsNew(n)) news.push(n);
    if (news.every((n) => !a.fillsNow(n) || a.alike(n, n)))
      return { deletes: [], orders: [], inserts: [], ofTheirs: (n) => n, ofNow: (n) => n, fresh: new Set(news.filter((n) => !a.fillsNow(n))), clashes: [] };
  }
  const end = a.nowEnd + a.theirsEnd + 2;
  const head: Node = { now: null, theirs: null, before: null, after: null };
  const byBase = new Map<number, Node>();
  let last = head;
  for (let n = 1; n <= end; n++) {
    const node: Node = { now: n, theirs: null, before: null, after: null };
    put(last, node);
    last = node;
    const base = a.now.from(n);
    if (base !== null) byBase.set(base, node);
  }
  const clashes: LineClash[] = [];
  const gone = a.theirs.runs(LAST).flatMap((run) => (run.to === null ? Array.from({ length: run.count }, (_, k) => run.from + k) : []));
  for (const base of [...gone, ...goneLast]) {
    const node = byBase.get(base);
    if (node === undefined || !a.wantsGone(base)) continue;
    if (a.typedNow(base)) {
      clashes.push({ kind: "gone", base, by: "theirs" });
      continue;
    }
    drop(node);
    byBase.delete(base);
  }
  // The blank places of rows that `now` took out, and wrote nothing on, close up where `theirs` wrote more under them.
  for (const base of a.goneLastNow) {
    const node = byBase.get(base);
    if (node === undefined || a.typedTheirs(base) || a.typedNow(base) || (a.theirs.to(base) ?? a.theirsEnd) >= a.theirsEnd) continue;
    drop(node);
    byBase.delete(base);
  }
  // One that `theirs` typed on comes back whole.
  for (const base of a.backNow) {
    const node = byBase.get(base);
    if (node === undefined) continue;
    drop(node);
    byBase.delete(base);
  }
  for (const run of a.theirs.reordered) if (a.wantsOrder(run)) reorder(a, run, byBase, clashes);
  const fresh = new Set<number>();
  bring(a, head, byBase, fresh, clashes);
  return { ...told(head, end), fresh, clashes };
}

/** The base lines of a run put in the order `theirs` has them, in the places they have in `now`. */
function reorder(a: LineAsk, run: Reordered, byBase: ReadonlyMap<number, Node>, clashes: LineClash[]): void {
  const own: { readonly base: number; readonly node: Node; readonly to: number }[] = [];
  for (let base = run.first; base <= run.last; base++) {
    const [node, to] = [byBase.get(base), a.theirs.to(base)];
    if (node !== undefined && to !== null) own.push({ base, node, to });
  }
  const theirs = [...own].sort((x, y) => x.to - y.to);
  const here = [...own].sort((x, y) => (x.node.now ?? 0) - (y.node.now ?? 0));
  if (here.every((x, k) => x === theirs[k])) return;
  if (here.some((x, k) => x !== own[k])) {
    clashes.push({ kind: "order", run });
    if (a.prefer === "now") return;
  }
  // Rows that `now` put in under one of a block that went elsewhere as one go with it; among rows that were sorted they
  // stay where they are.
  const steps = theirs.filter((x, k) => { const before = theirs[k - 1]; return before !== undefined && x.base !== before.base + 1; }).length;
  const isBlocks = steps <= MOST_BLOCKS && steps * 3 <= theirs.length;
  const owns = new Set(own.map((x) => x.node));
  const under = new Map<Node, Node[]>();
  if (isBlocks)
    for (const { node } of own) {
      const list: Node[] = [];
      for (let n = node.after; n !== null && !owns.has(n) && n.now !== null && isNewIn(a.now, n.now) && a.fillsNow(n.now); n = n.after) list.push(n);
      for (const n of list) drop(n);
      under.set(node, list);
    }
  // Each node is lifted out and set where the one that has its place now was.
  const places = here.map(({ node }) => {
    const mark: Node = { now: null, theirs: null, before: null, after: null };
    if (node.before !== null) put(node.before, mark);
    drop(node);
    return mark;
  });
  for (const [k, { node }] of theirs.entries()) {
    const mark = places[k];
    if (mark === undefined) continue;
    put(mark, node);
    drop(mark);
    for (const n of (under.get(node) ?? []).toReversed()) put(node, n);
  }
}
/** Rows in more runs than this went elsewhere by a sort, and not as blocks that somebody moved. */
const MOST_BLOCKS = 4;

/** Gives each line of `theirs` its node: the one its base line has, or for a new one a place after the line before it. */
function bring(a: LineAsk, head: Node, byBase: ReadonlyMap<number, Node>, fresh: Set<number>, clashes: LineClash[]): void {
  let at = head;
  let news: Map<string, Node[]> | null = null;
  /** The last line of `theirs` that went before a total which `now` put in: those that follow it do too. */
  let over = 0;
  /** A line that `now` put in too, wherever it did. */
  const putInToo = (t: number): Node | null => {
    const word = a.wordTheirs(t);
    if (word === "") return null;
    if (news === null) {
      news = new Map();
      for (let n = head.after; n !== null; n = n.after)
        if (n.now !== null && n.theirs === null && a.fillsNow(n.now) && isNewIn(a.now, n.now)) news.set(a.wordNow(n.now), [...(news.get(a.wordNow(n.now)) ?? []), n]);
    }
    return news.get(word)?.find((n) => n.theirs === null) ?? null;
  };
  for (let t = 1; t <= a.theirsEnd; t++) {
    const base = a.theirs.from(t);
    const node = base === null ? undefined : byBase.get(base);
    const isNew = a.wantsNew(t);
    if (isNew && over === t - 1 && over > 0 && !a.isTotalTheirs(t)) {
      put(at, { now: null, theirs: t, before: null, after: null });
      at = at.after ?? at;
      fresh.add(t);
      over = t;
      continue;
    }
    if (node !== undefined && !(isNew && node.now !== null && a.fillsNow(node.now) && !a.alike(t, node.now))) {
      // Its blank place went to one that `theirs` put in before it.
      if (node.theirs !== null) continue;
      const isFirst = isNew && !(node.now !== null && a.fillsNow(node.now));
      const elsewhere = isFirst ? putInToo(t) : null;
      if (elsewhere !== null) {
        elsewhere.theirs = t;
        continue;
      }
      node.theirs = t;
      if (isFirst) fresh.add(t);
      at = node;
      continue;
    }
    // Two rows written on the same blank one: that of `now` stands there, and the other goes under it, and after the one it follows.
    const isAfter = node !== undefined && fresh.has(t - 1) && isBefore(node, at);
    if (node !== undefined && !isAfter) at = node;
    if (base !== null && node === undefined) {
      if (!a.typedTheirs(base)) continue;
      clashes.push({ kind: "gone", base, by: "now" });
    } else if (!isNew) {
      // One that is not to come over and that `now` has already is that one.
      const its = base === null && a.fillsTheirs(t) ? (at.after !== null && at.after.now !== null && at.after.theirs === null && isNewIn(a.now, at.after.now) && a.alike(t, at.after.now) ? at.after : putInToo(t)) : null;
      if (its !== null) at = its;
      if (its !== null) its.theirs = t;
      continue;
    }
    // A blank line is the room for the one that `now` put in at the same place, or the same one.
    const beside = node === undefined ? at.after : null;
    if (base === null && !a.fillsTheirs(t) && beside !== null && beside.now !== null && beside.theirs === null && a.now.from(beside.now) === null) {
      beside.theirs = t;
      at = beside;
      continue;
    }
    const isOwn = (n: Node | null): n is Node => n !== null && n.now !== null && n.theirs === null && a.fillsNow(n.now) && isNewIn(a.now, n.now);
    let same: Node | null = null;
    let under = at;
    let isOver = false;
    for (let n = node === undefined || isAfter ? at.after : node; isOwn(n) || (n === node && !isAfter); n = n.after) {
      if (n === null) break;
      if (n.now !== null && a.alike(t, n.now) && n.theirs === null) same ??= n;
      if (!isOver && n.now !== null && a.isTotalNow(n.now) && !a.isTotalTheirs(t)) {
        isOver = true;
        if (n === node) under = n.before ?? under;
      }
      // Before one that `theirs` has further down as well.
      if (same === null && n !== node && n.now !== null && hasLater(a, t, n.now)) break;
      if (!isOver) under = n;
    }
    if (same !== null) {
      same.theirs = t;
      at = same;
      continue;
    }
    const elsewhere = putInToo(t);
    if (elsewhere !== null) {
      elsewhere.theirs = t;
      continue;
    }
    if (isOver) over = t;
    const next = under.after;
    const isBlank = !isOver && node !== undefined && next !== null && next.now !== null && next.theirs === null && !a.fillsNow(next.now) && blankIn(a, next.now);
    if (isBlank) next.theirs = t;
    else put(under, { now: null, theirs: t, before: null, after: null });
    at = (isBlank ? next : under.after) ?? under;
    fresh.add(t);
  }
}

/** Whether one of the new lines that follow one of `theirs` there is a new one of `now`. */
function hasLater(a: LineAsk, t: number, now: number): boolean {
  for (let k = t + 1; k <= a.theirsEnd && k <= t + MOST_LATER && a.fillsTheirs(k) && isNewIn(a.theirs, k); k++) if (a.alike(k, now)) return true;
  return false;
}
const MOST_LATER = 40;

/** Whether one of the lines of `now` that follow one another there comes before another. */
function isBefore(a: Node, b: Node): boolean {
  for (let n: Node | null = a; n !== null; n = n.after) if (n === b) return a !== b;
  return false;
}
/** Whether a line of `now` was put in there, or written where a blank one stood. */
const isNewIn = (now: AxisMap, n: number): boolean => now.from(n) === null || now.isBlank(now.from(n) ?? 0);
/** Whether the base line of one of `now` is blank in `theirs` too, or none of its. */
const blankIn = (a: LineAsk, n: number): boolean => {
  const base = a.now.from(n);
  const t = base === null ? null : a.theirs.to(base);
  return t === null || !a.fillsTheirs(t);
};

function told(head: Node, end: number): Pick<MergedLines, "deletes" | "orders" | "inserts" | "ofTheirs" | "ofNow"> {
  const [ofTheirs, ofNow] = [new Map<number, number>(), new Map<number, number>()];
  const kept: number[] = [];
  const inserts: { at: number; count: number }[] = [];
  let line = 0;
  for (let n = head.after; n !== null; n = n.after) {
    line++;
    if (n.theirs !== null) ofTheirs.set(n.theirs, line);
    if (n.now === null) {
      const same = inserts.at(-1);
      if (same?.at === kept.length + 1) same.count++;
      else inserts.push({ at: kept.length + 1, count: 1 });
    } else {
      ofNow.set(n.now, line);
      kept.push(n.now);
    }
  }
  const deletes: { first: number; last: number }[] = [];
  const rank = new Map<number, number>();
  for (let n = 1, k = 0; n <= end; n++) {
    if (ofNow.has(n)) {
      rank.set(n, ++k);
      continue;
    }
    const run = deletes.at(-1);
    if (run?.last === n - 1) run.last = n;
    else deletes.push({ first: n, last: n });
  }
  const orders: { top: number; order: number[] }[] = [];
  let [start, far] = [0, 0];
  for (let k = 0; k < kept.length; k++) {
    far = Math.max(far, rank.get(kept[k] ?? 0) ?? 0);
    if (far > k + 1) continue;
    if (k > start) orders.push({ top: start + 1, order: kept.slice(start, k + 1).map((n) => rank.get(n) ?? 0) });
    start = k + 1;
  }
  const past = line - end;
  return {
    deletes: deletes.reverse(),
    orders,
    inserts: inserts.reverse(),
    ofTheirs: (n) => ofTheirs.get(n) ?? null,
    ofNow: (n) => (n > end ? n + past : (ofNow.get(n) ?? null)),
  };
}
