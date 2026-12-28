// A part's new text tokenized where it differs from the text it was: the tokens of what is the same are the old ones,
// moved. A write changes a paragraph of thousands, and the reading of a part goes on from what is told here of the rest.
import { apart } from "@agentic-office/contracts/marks";
import { attributesOf, tokenAt } from "./access.ts";
import { decodeAttribute } from "./escape.ts";
import { isRoom, TOKEN, tokenizeInside, type XmlTokens } from "./tokenize.ts";

/** Two texts are the same up to `from`, and from `was` in the one and `now` in the other to their ends. */
export interface Stretch {
  readonly from: number;
  readonly was: number;
  readonly now: number;
}

const STEP = 1 << 16;

/** How far two texts are the same from `a` in the one and `b` in the other on. */
function alikeFrom(was: string, a: number, now: string, b: number): number {
  const most = Math.min(was.length - a, now.length - b);
  let n = 0;
  while (n + STEP <= most && was.slice(a + n, a + n + STEP) === now.slice(b + n, b + n + STEP)) n += STEP;
  while (n < most && was.charCodeAt(a + n) === now.charCodeAt(b + n)) n++;
  return n;
}

export function changedIn(was: string, now: string): Stretch {
  const from = alikeFrom(was, 0, now, 0);
  const most = Math.min(was.length, now.length) - from;
  const [a, b] = [was.length, now.length];
  let back = 0;
  while (back + STEP <= most && was.slice(a - back - STEP, a - back) === now.slice(b - back - STEP, b - back)) back += STEP;
  while (back < most && was.charCodeAt(a - back - 1) === now.charCodeAt(b - back - 1)) back++;
  return { from, was: a - back, now: b - back };
}

/** Tokens [from, to) of the old part, which stand in the new one from `at` on. */
export interface Copied {
  readonly from: number;
  readonly to: number;
  readonly at: number;
}
export interface Again {
  readonly tokens: XmlTokens;
  /** In order. An element is as it was where its start and its end tag are in one of these. */
  readonly copied: readonly Copied[];
  /** The new text between them, each an element or more, whole, and the old text that stood there. */
  readonly fresh: readonly string[];
  readonly gone: readonly string[];
}

/** An element of more text than this is looked through for the children that are as they were. */
const WHOLE = 1 << 14;
/** A child of less text than this may stand anywhere, and says nothing of where the old part goes on. */
const TELLING = 100;
/** So many changed children that no later one is found of are looked for, each through the text that is left. */
const LOST = 50;

/** The start tag of the innermost element whose content holds the stretch, `from` or one round it; -1 for none. */
function holderOf(t: XmlTokens, s: Stretch, from: number): number {
  let el = from;
  while (el >= 0) {
    const holds = t.kind[el] === TOKEN.start && (t.start[el + 1] ?? 0) <= s.from && s.was <= (t.start[t.pair[el] ?? el] ?? 0);
    if (holds) return el;
    el = t.parent[el] ?? -1;
  }
  return -1;
}

/** The child of `el` that holds the character at `at`, by its first token. */
function childAt(t: XmlTokens, el: number, at: number): number {
  let i = tokenAt(t, at);
  while ((t.parent[i] ?? -1) !== el && i > el) i = t.parent[i] ?? -1;
  return t.kind[i] === TOKEN.end ? (t.pair[i] ?? i) : i;
}

const past = (t: XmlTokens, i: number): number => (t.kind[i] === TOKEN.start ? (t.pair[i] ?? i) + 1 : i + 1);

/** The namespaces bound inside an element, by prefix. */
function boundIn(t: XmlTokens, el: number): Map<string, string> {
  const out = new Map<string, string>();
  for (let e = el; e >= 0; e = t.parent[e] ?? -1)
    for (const a of attributesOf(t, e)) {
      const prefix = a.name === "xmlns" ? "" : a.name.startsWith("xmlns:") ? a.name.slice(6) : null;
      if (prefix !== null && !out.has(prefix)) out.set(prefix, decodeAttribute(a.raw));
    }
  return out;
}

/** The end of the last element before `b` of the children of `el` from `c` on whose text is over before `at`, or c. */
function wholeTo(t: XmlTokens, el: number, c: number, b: number, at: number): number {
  let to = at >= (t.start[b] ?? 0) ? b : childAt(t, el, at);
  while (to > c && t.kind[to - 1] !== TOKEN.end && t.kind[to - 1] !== TOKEN.empty) to--;
  return to;
}

/** A run of the new part: old tokens as they were, or new text between two offsets. */
type Run = { readonly from: number; readonly to: number } | { readonly text: string };

/** The old children [a, b) as they stand in the new text from `at` to `end`, with the new text between them. */
function runsOf(t: XmlTokens, source: string, el: number, a: number, b: number, at: number, end: number): Run[] {
  const runs: Run[] = [];
  let gap = at;
  let lost = 0;
  const same = (from: number, to: number, where: number): void => {
    if (where > gap) runs.push({ text: source.slice(gap, where) });
    const last = runs.at(-1);
    if (last !== undefined && "to" in last && last.to === from) runs[runs.length - 1] = { from: last.from, to };
    else runs.push({ from, to });
    gap = where + (t.start[to] ?? 0) - (t.start[from] ?? 0);
  };
  /** The child from token `c` on, with the text before it: an element with it ends where a tag does. */
  const childFrom = (c: number): { readonly e: number; readonly to: number; readonly text: string } | null => {
    let e = c;
    while (e < b && t.kind[e] !== TOKEN.start && t.kind[e] !== TOKEN.empty) e++;
    if (e >= b) return null;
    const to = past(t, e);
    return { e, to, text: t.source.slice(t.start[c], t.start[to]) };
  };
  const stands = (text: string, where: number): boolean => where + text.length <= end && source.startsWith(text, where);
  for (let c = a; c < b && lost < LOST;) {
    const start = t.start[c] ?? 0;
    const whole = wholeTo(t, el, c, b, start + Math.min(alikeFrom(t.source, start, source, gap), end - gap));
    if (whole > c) {
      same(c, whole, gap);
      c = whole;
      continue;
    }
    const child = childFrom(c);
    if (child === null) break;
    const { e, to, text } = child;
    // The one after it stands behind the one that is there in its place, or where it stood itself.
    const next = childFrom(to);
    const close = next === null || t.kind[e] !== TOKEN.start ? "" : `</${t.source.slice((t.start[e] ?? 0) + 1, t.nameEnd[e])}>`;
    const behind = close === "" ? -1 : source.indexOf(close, gap);
    const where = next === null ? undefined : [behind < 0 ? end : behind + close.length, gap].find((w) => stands(next.text, w));
    if (next !== null && where !== undefined) {
      same(to, next.to, where);
      c = next.to;
      continue;
    }
    if (text.length >= TELLING) {
      const where = source.indexOf(text, gap);
      if (where < 0 || where + text.length > end) lost++;
      // The text before it is one with what the new text ends in.
      else if (where > gap) same(e, to, where + (t.start[e] ?? 0) - (t.start[c] ?? 0));
      else same(c, to, where);
    }
    c = to;
  }
  if (gap < end) runs.push({ text: source.slice(gap, end) });
  return runs;
}

/**
 * The tokens of `source`, as tokenizeXml gives them, from those of the text it was; null where the change is not
 * within the root element, or the new text is not well formed: tokenizeXml says how.
 */
export function tokenizeAgain(t: XmlTokens, source: string): Again | null {
  const s = changedIn(t.source, source);
  // A word struck in a run ends the run before it and starts one after it: the new text is whole one or two elements out.
  for (let el = holderOf(t, s, tokenAt(t, s.from)); el >= 0; el = holderOf(t, s, t.parent[el] ?? -1)) {
    const again = againIn(t, source, s, el);
    if (again !== null) return again;
  }
  return null;
}

/** The kind of the first token from i on, `step` by `step`, that is no room. */
function kindFrom(t: XmlTokens, i: number, step: 1 | -1): number {
  while (i >= 0 && i < t.count && isRoom(t, i)) i += step;
  return t.kind[i] ?? TOKEN.end;
}

/**
 * The room before token `to` that `need` tokens more before token `from` use up, none where it is not enough: what
 * stands beside the elements after it, so that each of them stays whole.
 */
function roomFor(t: XmlTokens, from: number, to: number, need: number): number[] {
  const out: number[] = [];
  for (let i = from; i < to && out.length < need; i = past(t, i)) if (isRoom(t, i)) out.push(i);
  return out.length < need ? [] : out;
}

/**
 * Where the old tokens [from, to) go, of which the first stands at `at` or, in a part with room, past more of it: all
 * where they were once the room behind the first of them has taken up what is new before them.
 */
function placed(t: XmlTokens, from: number, to: number, at: number): Copied[] {
  if (!t.roomy || at <= from) return [{ from, to, at: t.roomy ? from : at }];
  const out: Copied[] = [];
  let [next, into] = [from, at];
  for (const used of [...roomFor(t, from, to, at - from), to]) {
    if (used > next) out.push({ from: next, to: used, at: into });
    into += used - next;
    next = used + 1;
  }
  return out;
}

/** tokenizeAgain by the children of `el`, whose content holds the change; null where the new ones are not whole. */
function againIn(t: XmlTokens, source: string, s: Stretch, el: number): Again | null {
  const close = t.pair[el] ?? el;
  const moved = s.now - s.was;
  const a = s.from === t.start[el + 1] ? el + 1 : childAt(t, el, s.from - 1);
  const b = s.was === t.start[close] ? close : past(t, childAt(t, el, s.was));
  const at = t.start[a] ?? 0;
  const end = (t.start[b] ?? 0) + moved;
  const middle: Run[] = end - at > WHOLE ? runsOf(t, source, el, a, b, at, end) : end > at ? [{ text: source.slice(at, end) }] : [];
  const bound = boundIn(t, el);
  const parts = middle.map((r) => ("text" in r ? { ...r, tokens: tokenizeInside(r.text, bound) } : r));
  /** Where each run of old tokens stands, those after the change the last. */
  const runs: (readonly Copied[])[] = [];
  let count = a;
  let before = TOKEN.end as number;
  for (const r of [...parts, { from: b, to: t.count }]) {
    if ("text" in r) {
      if (r.tokens === null) return null;
      // Text that goes on in the next run is one token, which neither of them holds.
      if (before === TOKEN.text && r.tokens.kind[0] === TOKEN.text) return null;
      count += r.tokens.count;
      before = r.tokens.kind[r.tokens.count - 1] ?? TOKEN.end;
    } else {
      if (before === TOKEN.text && kindFrom(t, r.from, 1) === TOKEN.text) return null;
      const run = placed(t, r.from, r.to, count);
      const last = run.at(-1) ?? { from: r.from, to: r.to, at: count };
      runs.push(run);
      count = last.at + last.to - last.from;
      before = kindFrom(t, r.to - 1, -1);
    }
  }
  const kind = new Uint8Array(count);
  const start = new Uint32Array(count + 1);
  const nameEnd = new Uint32Array(count);
  const pair = new Int32Array(count);
  const parent = new Int32Array(count);
  const copied: Copied[] = [];
  /** Room of its own up to token `to`: no element holds it but `el`. */
  const leave = (to: number): void => {
    for (; next < to; next++) [kind[next], start[next], nameEnd[next], pair[next], parent[next]] = [TOKEN.text, offset, offset, -1, el];
  };
  /** Old tokens [from, to) from `at` on, `chars` further; what they name outside themselves is in `el` or round it. */
  const copy = ({ from, to, at }: Copied, chars: number): void => {
    if (to <= from) return;
    copied.push({ from, to, at });
    const shift = at - from;
    kind.set(t.kind.subarray(from, to), at);
    for (let i = from; i < to; i++) {
      start[i + shift] = (t.start[i] ?? 0) + chars;
      nameEnd[i + shift] = (t.nameEnd[i] ?? 0) + chars;
      const p = t.pair[i] ?? -1;
      pair[i + shift] = p < from ? p : p + shift;
      const up = t.parent[i] ?? -1;
      parent[i + shift] = up < from ? up : up + shift;
    }
  };
  kind.set(t.kind.subarray(0, a));
  start.set(t.start.subarray(0, a));
  nameEnd.set(t.nameEnd.subarray(0, a));
  pair.set(t.pair.subarray(0, a));
  parent.set(t.parent.subarray(0, a));
  copied.push({ from: 0, to: a, at: 0 });
  const rest = runs.at(-1) ?? [];
  for (let e = el; e >= 0; e = t.parent[e] ?? -1) {
    const end = t.pair[e] ?? e;
    const c = rest.find((x) => x.from <= end && end < x.to);
    pair[e] = c === undefined ? end : end - c.from + c.at;
  }
  let next = a;
  let offset = at;
  const fresh: string[] = [];
  let k = 0;
  for (const r of [...parts, { from: b, to: t.count }]) {
    if (!("text" in r)) {
      const run = runs[k++] ?? [];
      leave(run[0]?.at ?? next);
      const chars = offset - (t.start[r.from] ?? 0);
      for (const c of run) {
        copy(c, chars);
        next = c.at + c.to - c.from;
      }
      offset = (t.start[r.to] ?? 0) + chars;
      continue;
    }
    const x = r.tokens;
    if (x === null) return null;
    fresh.push(apart(r.text));
    kind.set(x.kind, next);
    for (let i = 0; i < x.count; i++) {
      start[next + i] = (x.start[i] ?? 0) + offset;
      nameEnd[next + i] = (x.nameEnd[i] ?? 0) + offset;
      const p = x.pair[i] ?? -1;
      pair[next + i] = p < 0 ? p : p + next;
      const up = x.parent[i] ?? -1;
      parent[next + i] = up < 0 ? el : up + next;
    }
    next += x.count;
    offset += r.text.length;
  }
  start[count] = source.length;
  const gone = copied.flatMap((c, k) => {
    const [from, to] = [c.to, copied[k + 1]?.from ?? t.count];
    return (t.start[from] ?? 0) < (t.start[to] ?? 0) ? [apart(t.source.slice(t.start[from], t.start[to]))] : [];
  });
  return { tokens: { source, count, kind, start, nameEnd, pair, parent, root: t.root, roomy: t.roomy }, copied, fresh, gone };
}

interface From {
  readonly was: WeakRef<XmlTokens>;
  readonly copied: readonly Copied[];
}
/** The tokens a part's were made again from, the nearest first: of an earlier draft that is still held. */
const FROM = new WeakMap<XmlTokens, readonly From[]>();
const EARLIER = 6;

/** What is copied of what was copied: `later`, whose old tokens `earlier` places in a part before that. */
function through(later: readonly Copied[], earlier: readonly Copied[]): Copied[] {
  return later.flatMap((l) =>
    earlier.flatMap((e): Copied[] => {
      const [from, to] = [Math.max(l.from, e.at), Math.min(l.to, e.at + e.to - e.from)];
      return from >= to ? [] : [{ from: from - e.at + e.from, to: to - e.at + e.from, at: from - l.from + l.at }];
    }),
  );
}

export function madeFrom(now: XmlTokens, was: XmlTokens, copied: readonly Copied[]): void {
  const further = (FROM.get(was) ?? []).map((f): From => ({ was: f.was, copied: through(copied, f.copied) }));
  FROM.set(now, [{ was: new WeakRef(was), copied }, ...further].slice(0, EARLIER));
}

/** The nearest earlier tokens of the part that `known` has something of, with that and what is copied of them. */
export function earlier<T>(
  t: XmlTokens,
  known: (was: XmlTokens) => T | undefined,
): { readonly was: T; readonly copied: readonly Copied[] } | null {
  for (const f of FROM.get(t) ?? []) {
    const tokens = f.was.deref();
    const was = tokens === undefined ? undefined : known(tokens);
    if (was !== undefined) return { was, copied: f.copied };
  }
  return null;
}

/** The old tokens [from, to) that hold all an edit changed or moved: every other stands where it stood. */
export function stirred(copied: readonly Copied[], count: number): { readonly from: number; readonly to: number } {
  const from = copied[0]?.at === 0 && copied[0].from === 0 ? copied[0].to : 0;
  const last = copied.at(-1);
  return { from, to: last !== undefined && last.at === last.from && last.to === count ? Math.max(from, last.from) : count };
}

/** The tokens of a part that were not copied, by where each copied stretch stands in it. */
export function* others(copied: readonly Copied[], count: number, side: (c: Copied) => number): Generator<readonly [number, number]> {
  let at = 0;
  for (const c of copied) {
    if (side(c) > at) yield [at, side(c)];
    at = side(c) + c.to - c.from;
  }
  if (at < count) yield [at, count];
}
