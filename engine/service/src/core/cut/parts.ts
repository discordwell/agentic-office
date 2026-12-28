// Which line of a cut each line of the small file is now, or is a part of: Enter parts a line, Backspace makes two one, and
// words change meanwhile. So the words of both are laid side by side, and a line belongs to the one that most of its words
// are of. What has no words of any is known by its id or a mark that it took along, or stands between two parts of one; any
// other came by itself.
import { attr, type Named } from "../wml/index.ts";
import { textContent } from "../xml/index.ts";
import { aligned, alignedAlone, markupOf, wordsOf, type Pair } from "./align.ts";

export interface Parted {
  readonly pairs: readonly Pair[];
  /** Blank parts of a line in front of the first with words, each with the line. */
  readonly fronts: ReadonlyMap<number, number>;
  /** Blank parts behind that one. */
  readonly blanks: ReadonlySet<number>;
}

interface Token {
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
function tokensOf(n: Named, el: number, line: number): Token[] {
  let text = "";
  const things: string[] = [];
  for (let i = el; i <= (n.t.pair[el] ?? el); i++) {
    const name = n.name[i] ?? "";
    if (name === "w:t" || name === "w:delText") text += textContent(n.t, i);
    else if (THINGS.has(name)) {
      text += THING;
      things.push(markupOf(n, i));
      i = Math.max(i, n.t.pair[i] ?? i);
    } else if ((name === "w:tab" || name === "w:br" || name === "w:cr") && n.name[n.t.parent[i] ?? -1] === "w:r") text += " ";
  }
  return (text.match(/[\p{L}\p{N}\p{M}]+|[^\s\p{L}\p{N}\p{M}]/gu) ?? []).map((says) => (says === THING ? { says: things.shift() ?? says, weight: WORD, line } : { says, weight: says.length, line }));
}
/** The marks of comments and bookmarks in a line. */
function marksIn(n: Named, el: number): string[] {
  const out: string[] = [];
  for (let i = el; i <= (n.t.pair[el] ?? el); i++) if (/^w:(?:(?:bookmark|commentRange)(?:Start|End)|commentReference)$/u.test(n.name[i] ?? "")) out.push(`${n.name[i]} ${attr(n, i, "w", "id") ?? ""}`);
  return out;
}
const weightOf = (tokens: readonly Token[]): number => tokens.reduce((sum, t) => sum + t.weight, 0);

/** Above so many pairs of words the lines are paired as they are. */
const MOST = 4_000_000;
/** How many letters each line of `y` has of each of `x`, in the order of both; null where there are too many words. */
function sharedBy(x: readonly Token[], y: readonly Token[]): Map<string, number> | null {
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

/**
 * `was`: the lines of the cut in `c`; `now`: those of the small file as it is in `j`; `idOf`: Word's id of such a line in the
 * file that somebody handed in.
 */
export function partsOf(c: Named, was: readonly number[], j: Named, now: readonly number[], idOf: { readonly was: (el: number) => string | null; readonly now: (el: number) => string | null }): Parted {
  const [pairs, fronts, blanks]: [Pair[], Map<number, number>, Set<number>] = [[], new Map(), new Set()];
  let [a, b]: [number[], number[]] = [[], []];
  const flush = (): void => {
    if (b.length > 0 && a.length > 0) pairs.push(...stretch(c, a, j, b, idOf, fronts, blanks));
    else pairs.push(...a.map((el) => ({ was: el, now: null, same: false })), ...b.map((el) => ({ was: null, now: el, same: false })));
    [a, b] = [[], []];
  };
  const named = new Map(now.map((el) => [idOf.now(el), el] as const));
  /** Whether a line is what it was, with nothing in front of it that has its id now, as after Enter there. */
  const isItself = (x: number, y: number): boolean => tokensOf(c, x, 0).length > 0 && (named.get(idOf.was(x) ?? "") ?? y) === y;
  // What is the same stands, and so does a table or a control, which nobody parts.
  for (const p of aligned(c, was, j, now)) {
    if (p.was !== null && p.now !== null && (c.name[p.was] !== "w:p" || (p.same && isItself(p.was, p.now)))) {
      flush();
      pairs.push(p);
      continue;
    }
    if (p.was !== null) a.push(p.was);
    if (p.now !== null) b.push(p.now);
  }
  flush();
  return { pairs, fronts, blanks };
}

/** The lines between two that stand. */
function stretch(c: Named, a: readonly number[], j: Named, b: readonly number[], idOf: Parameters<typeof partsOf>[4], fronts: Map<number, number>, blanks: Set<number>): Pair[] {
  const lines = (n: Named, some: readonly number[]): Token[][] => some.map((el, k) => (n.name[el] === "w:p" ? tokensOf(n, el, k) : []));
  const [x, y] = [lines(c, a), lines(j, b)];
  const shared = sharedBy(x.flat(), y.flat());
  if (shared === null) return alignedAlone(c, a, j, b);
  const has = (i: number, k: number): number => shared.get(`${i} ${k}`) ?? 0;
  const isOf = (i: number, k: number): boolean => has(i, k) > 0 && 2 * has(i, k) >= Math.min(weightOf(x[i] ?? []), weightOf(y[k] ?? []));
  /** The line that each is, or is a part of; of two that were made one it is the first. */
  const home: (number | null)[] = b.map((_, k) => {
    const first = a.findIndex((_x, i) => isOf(i, k));
    return first < 0 ? null : first;
  });
  const before = (k: number): number | null => home.slice(0, k).findLast((h) => h !== null) ?? null;
  const after = (k: number): number | null => home.slice(k + 1).find((h) => h !== null) ?? null;
  const [ids, marks] = [a.map(idOf.was), a.map((el) => marksIn(c, el))];
  for (const [k, el] of b.entries()) {
    if (home[k] !== null) continue;
    const id = idOf.now(el);
    const named = id === null || ids.indexOf(id) !== ids.lastIndexOf(id) ? -1 : ids.indexOf(id);
    // A blank one took a mark along that was in the line, as Enter in front of its words does, or is the one that had it.
    const took = named >= 0 || (y[k]?.length ?? 0) > 0 ? [] : [...a.keys()].filter((i) => marksIn(j, el).some((mark) => marks[i]?.includes(mark)));
    const own = took.find((i) => (x[i]?.length ?? 0) === 0) ?? took[0] ?? named;
    if (own >= 0 && (before(k) ?? own) <= own && own <= (after(k) ?? own)) home[k] = own;
  }
  // What stands between two parts of a line is in it.
  for (const k of b.keys()) if (home[k] === null && before(k) !== null && before(k) === after(k)) home[k] = before(k);
  // Of a line that lost only what it began with, what stands there now came in that place, but where the one above lost its
  // end, or a line between the two has none any more.
  const first = (tokens: readonly Token[] | undefined, k: number): boolean => tokens?.[0] !== undefined && tokens[0].says === y[k]?.[0]?.says;
  const last = (tokens: readonly Token[] | undefined, k: number): boolean => tokens?.at(-1) === undefined || tokens.at(-1)?.says === y[k]?.at(-1)?.says;
  for (const k of b.keys()) {
    const [next, above] = [home[k + 1] ?? null, k === 0 ? null : (home[k - 1] ?? null)];
    if (home[k] !== null || next === null || next !== (above ?? -1) + 1 || (y[k]?.length ?? 0) === 0) continue;
    const ends = above === null ? k === 0 : last(x[above], k - 1);
    const its = [...home.keys()].filter((i) => home[i] === next && (y[i]?.length ?? 0) > 0);
    if (ends && its[0] !== undefined && !first(x[next], its[0]) && last(x[next], its.at(-1) ?? k)) home[k] = next;
  }

  const out: Pair[] = [];
  let [from, loose]: [number, number[]] = [0, []];
  /** The lines of the cut before the i-th that no line is of now, with those that came by themselves. */
  const settle = (to: number, above: number | null): void => {
    const rest = a.slice(from, to).map((el, k) => ({ el, i: from + k }));
    const joined = rest.filter(({ i }) => above !== null && isOf(i, above));
    out.push(...joined.map(({ el }) => ({ was: el, now: null, same: false })));
    out.push(...alignedAlone(c, rest.filter((r) => !joined.includes(r)).map((r) => r.el), j, loose));
    loose = [];
  };
  for (let k = 0; k < b.length; k++) {
    const own = home[k] ?? null;
    if (own === null) {
      loose.push(b[k] ?? -1);
      continue;
    }
    settle(own, k - loose.length - 1 < 0 ? null : k - loose.length - 1);
    let to = k;
    while (home[to + 1] === own) to++;
    const [line, parts] = [a[own] ?? -1, b.slice(k, to + 1)];
    // Its first part with words has its row, and a line that is blank now the row of the one that it was.
    const row = Math.max(0, parts.findIndex((_, i) => (y[k + i]?.length ?? 0) > 0));
    for (const [i, el] of parts.entries()) {
      if (i < row) fronts.set(el, line);
      else if (i > row && (y[k + i]?.length ?? 0) === 0) blanks.add(el);
      out.push(i === row ? { was: line, now: el, same: markupOf(c, line) === markupOf(j, el) } : { was: null, now: el, same: false });
    }
    [from, k] = [own + 1, to];
  }
  settle(a.length, b.length - loose.length - 1 < 0 ? null : b.length - loose.length - 1);
  return out;
}
