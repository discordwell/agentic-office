// A paragraph's words in three versions made one. Each version is a row of tokens: a word, a space, a sign, a field
// whole, an object. What `theirs` did to `base` is a row of edits, and so is what `now` did; edits at different words
// both stand, and where they meet, one side's do. A token has its state beside its words, the tracked changes and the
// link it stands in: where `theirs` changed that alone, the token of `now` takes it.
import { atomsOf, isResult, type Atom, type Wrap } from "../bring/atoms.ts";
import type { Named } from "../wml/index.ts";

type Mark = Extract<Atom, { k: "mark" }>;
export interface Token {
  /** What it reads: two tokens with one are the same word. */
  readonly key: string;
  readonly atoms: readonly Atom[];
  /** The marks before it, a bookmark's or a comment's, which read as nothing. */
  readonly marks: readonly Atom[];
}
export interface Row {
  readonly tokens: readonly Token[];
  /** The marks after the last token. */
  readonly tail: readonly Atom[];
}

const WORD = /[\p{L}\p{N}\p{M}_]/u;
/** Signs of scripts that set no space between words, each a word of its own. */
export const UNSPACED: RegExp = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Thai}\p{Script=Lao}\p{Script=Khmer}\p{Script=Myanmar}]/u;
const chainKey = (a: Atom): string => a.chain.map((w) => w.key).join("|");
const isMark = (a: Atom): a is Mark => a.k === "mark" || (a.k === "item" && a.key === "");

/** The end of a paragraph among the tokens of several. */
export const ENDS = "\u2029";
/** The paragraphs of a group as one row, each end but the last a token of its own. */
export function rowsOf(some: readonly { readonly atoms: readonly Atom[]; readonly end: Extract<Atom, { k: "split" }> }[], keyOf: (a: Extract<Atom, { k: "item" }>) => string): Row {
  const rows = some.map(({ atoms }) => rowOf(atoms, keyOf));
  const tokens = rows.flatMap((r, k) => (k === rows.length - 1 ? r.tokens : [...r.tokens, { key: ENDS, atoms: [some[k]?.end as Atom], marks: r.tail }]));
  return { tokens, tail: rows.at(-1)?.tail ?? [] };
}

/** A paragraph's atoms as tokens. `keyOf`: what an object or a note's mark is, so that another one reads otherwise. */
export function rowOf(atoms: readonly Atom[], keyOf: (a: Extract<Atom, { k: "item" }>) => string): Row {
  const tokens: Token[] = [];
  let marks: Atom[] = [];
  const add = (key: string, some: readonly Atom[]): void => {
    tokens.push({ key, atoms: some, marks });
    marks = [];
  };
  for (let i = 0; i < atoms.length; ) {
    const a = atoms[i] as Atom;
    if (isMark(a)) {
      marks.push(a);
      i++;
      continue;
    }
    const end = fieldEnd(atoms, i);
    if (end > i) {
      const some = atoms.slice(i, end);
      add(fieldKey(some), some);
      i = end;
      continue;
    }
    if (a.k !== "char") {
      add(a.k === "item" ? keyOf(a) : "¶", [a]);
      i++;
      continue;
    }
    let to = i + 1;
    if (WORD.test(a.ch) && !UNSPACED.test(a.ch))
      while (to < atoms.length) {
        const b = atoms[to] as Atom;
        if (b.k !== "char" || b.code || !WORD.test(b.ch) || UNSPACED.test(b.ch) || chainKey(b) !== chainKey(a)) break;
        to++;
      }
    const some = atoms.slice(i, to);
    add(some.map((x) => (x.k === "char" ? x.ch : "")).join(""), some);
    i = to;
  }
  return { tokens, tail: marks };
}

/** Where the field that begins at `i` ends, or `i` where none does. */
function fieldEnd(atoms: readonly Atom[], i: number): number {
  const a = atoms[i] as Atom;
  const simple = a.chain.find((w) => w.name === "w:fldSimple");
  if (simple !== undefined) {
    let to = i;
    while (to < atoms.length && (atoms[to] as Atom).chain.some((w) => w.key === simple.key)) to++;
    return to;
  }
  if (a.k !== "item" || a.key !== "⟦field begin⟧") return i;
  let depth = 0;
  for (let k = i; k < atoms.length; k++) {
    const b = atoms[k] as Atom;
    if (b.k !== "item") continue;
    if (b.key === "⟦field begin⟧") depth++;
    else if (b.key === "⟦field end⟧" && --depth === 0) return k + 1;
  }
  return i;
}
/** A field by its code and what it shows, but where that is worked out anew wherever it is shown. */
const SHOWN_ANEW = /^\s*(?:PAGE|NUMPAGES|SECTIONPAGES|SECTION|DATE|TIME|FILENAME|PRINTDATE|SAVEDATE|REF|PAGEREF|NOTEREF|STYLEREF|SEQ|TOC|INDEX)\b/iu;
function fieldKey(atoms: readonly Atom[]): string {
  const simple = atoms[0]?.chain.find((w) => w.name === "w:fldSimple");
  const code =
    simple === undefined
      ? atoms.map((a) => (a.k === "char" && a.code ? a.ch : "")).join("")
      : (/\sw:instr=(["'])(.*?)\1/su.exec(simple.open)?.[2] ?? "");
  const shown = SHOWN_ANEW.test(code) ? "" : atoms.map((a) => (a.k === "char" && !a.code && (simple !== undefined || isResult(a)) ? a.ch : "")).join("");
  return `⟦field ${code.trim().split(/\s+/u).slice(0, 2).join(" ")}: ${shown}⟧`;
}

/** Tokens [from, to) of one row in the place of which another has its [a, b). */
export interface Edit extends Stretch {
  /** The same edit as far to the left as it reads so: two hands' one edit is found at one place by it. */
  readonly slid: Stretch;
}
interface Stretch {
  readonly from: number;
  readonly to: number;
  readonly a: number;
  readonly b: number;
}
export interface Diff {
  readonly edits: readonly Edit[];
  /** By token of the first row: the token of the second that it is, or -1. */
  readonly at: Int32Array;
}

/** Above this many pairs of tokens the middle that differs is one edit. */
const MOST_CELLS = 6_000_000;
const weightOf = (key: string): number => (key === ENDS ? 20 : WORD.test(key) ? 2 + Math.min(key.length, 8) : key.startsWith("⟦") ? 6 : 1);

export function diffOf(x: readonly Token[], y: readonly Token[]): Diff {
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
      // As late as may be, as the tokens that both rows end with are paired: so one edit lies alike whatever follows it.
      if (best[i * w + j] === best[i * w + j + 1]) j++;
      else if (best[i * w + j] === best[(i + 1) * w + j]) i++;
      else at[head + i++] = head + j++;
    }
  }
  const edits: Stretch[] = [];
  let [from, a] = [0, 0];
  for (let i = 0; i <= x.length; i++) {
    const j = i === x.length ? y.length : (at[i] ?? -1);
    if (j < 0) continue;
    if (i > from || j > a) edits.push({ from, to: i, a, b: j });
    [from, a] = [i + 1, j + 1];
  }
  return { edits: edits.map((e) => ({ ...e, slid: slid(e, x, y, at) })), at };
}

/** Tokens put in or taken out beside one that reads as their last does can lie on either side of it: here, before it. */
function slid(e: Stretch, x: readonly Token[], y: readonly Token[], at: Int32Array): Stretch {
  let { from, to, a, b } = e;
  if (from < to && a < b) return e;
  const last = (): string | undefined => (from === to ? y[b - 1]?.key : x[to - 1]?.key);
  while (from > 0 && a > 0 && at[from - 1] === a - 1 && last() === x[from - 1]?.key) [from, to, a, b] = [from - 1, to - 1, a - 1, b - 1];
  return { from, to, a, b };
}

/** What becomes of `now`'s tokens: some go, and others come in before one, or after the last. */
export interface Plan {
  readonly gone: ReadonlySet<number>;
  /** By the token of `now` they come before: runs of `theirs`' tokens, each from one place there. */
  readonly put: Map<number, (readonly [number, number])[]>;
  /** Edits of `theirs` that met one of `now`'s at the same words. */
  readonly clashes: number;
  /** Both sides put words in at one place, and both stand. */
  readonly beside: boolean;
}

const words = (some: readonly Token[], from: number, to: number): string => some.slice(from, to).map((t) => t.key).join("\u0000");

/**
 * `theirs`' edits on `now`'s tokens. `takes`: whether an edit is asked for; `prefer`: whose words stand where both
 * sides' edits meet; `turned`: whether `now` struck a token, or decided a change it is in, which meets an edit of it;
 * `decided`: whether `theirs` decided a change that a token of `base` is in so that its words stay.
 */
export function planOf(
  rows: { readonly base: readonly Token[]; readonly theirs: readonly Token[]; readonly now: readonly Token[] },
  toTheirs: Diff,
  toNow: Diff,
  prefer: "now" | "theirs",
  takes: (e: Edit) => boolean,
  turned: (token: number) => boolean = () => false,
  decided: (token: number) => boolean = () => false,
): Plan {
  const gone = new Set<number>();
  const put = new Map<number, (readonly [number, number])[]>();
  const lay = (at: number, a: number, b: number): void => {
    if (b > a) put.set(at, [...(put.get(at) ?? []), [a, b]]);
  };
  /** The token of `now` before which a place of `base` lies, what `now` put in there before it. */
  const placeOf = (p: number): number => {
    const next = p < rows.base.length ? (toNow.at[p] ?? -1) : rows.now.length;
    if (next >= 0) return next;
    const e = toNow.edits.find((x) => x.from <= p && p <= x.to);
    return e === undefined ? rows.now.length : p === e.from && e.to > e.from ? e.a : e.b;
  };
  const meets = (t: Edit, n: Edit): boolean =>
    t.from === t.to && n.from === n.to
      ? false
      : t.from === t.to
        ? n.from < t.from && t.from < n.to
        : n.from === n.to
          ? t.from < n.from && n.from < t.to
          : Math.max(t.from, n.from) < Math.min(t.to, n.to);
  let clashes = 0;
  let beside = false;
  const done = new Set<Edit>();
  /** Both wrote at one place, much of it alike: what both have stands once, and what one has more stands with it. */
  const alike = (t: Stretch, n: Stretch): boolean => {
    const [mine, others] = [rows.now.slice(n.a, n.b), rows.theirs.slice(t.a, t.b)];
    if (mine.length === 0 || others.length === 0) return false;
    // Put in here before, right after what `now` wrote itself, with no space between.
    const read = (some: readonly Token[]): string => some.map((x) => x.key).join("");
    if (read(mine).endsWith(read(others))) return true;
    const d = diffOf(mine, others);
    const weight = (some: readonly Token[]): number => some.reduce((sum, x) => sum + weightOf(x.key), 0);
    const common = weight(mine.filter((_, k) => (d.at[k] ?? -1) >= 0));
    if (common * 2 < Math.min(weight(mine), weight(others))) return false;
    for (const e of d.edits) {
      if (e.from < e.to && e.a === e.b) continue;
      if (e.from < e.to) {
        clashes++;
        if (prefer === "now") continue;
        for (let k = e.from; k < e.to; k++) gone.add(n.a + k);
      }
      lay(n.a + e.from, t.a + e.a, t.a + e.b);
    }
    return true;
  };
  for (const t of toTheirs.edits) {
    if (done.has(t) || !takes(t)) continue;
    const same = toNow.edits.find((n) => n.slid.from === t.slid.from && n.slid.to === t.slid.to);
    if (same !== undefined && (words(rows.now, same.slid.a, same.slid.b) === words(rows.theirs, t.slid.a, t.slid.b) || alike(t.slid, same.slid))) continue;
    const met = toNow.edits.filter((n) => meets(t, n));
    if (met.length === 0 && Array.from({ length: t.to - t.from }, (_, k) => toNow.at[t.from + k] ?? -1).some((k) => k >= 0 && turned(k))) {
      clashes++;
      if (prefer === "now") continue;
    }
    // Both took words out and put none in: what either took is gone.
    if (met.length > 0 && !(t.a === t.b && met.every((n) => n.a === n.b))) {
      clashes++;
      if (prefer === "now") continue;
      // All that meets, on both sides, goes as `theirs` has it.
      let [from, to] = [t.from, t.to];
      const [mine, others] = [new Set([t]), new Set(met)];
      for (let grown = true; grown; ) {
        grown = false;
        for (const n of toNow.edits)
          if (!others.has(n) && [...mine].some((x) => meets(x, n))) grown = others.add(n).size > 0;
        for (const x of toTheirs.edits)
          if (!mine.has(x) && takes(x) && [...others].some((n) => meets(x, n))) grown = mine.add(x).size > 0;
      }
      for (const x of [...mine, ...others]) [from, to] = [Math.min(from, x.from), Math.max(to, x.to)];
      for (const x of mine) done.add(x);
      const [first, last] = [[...others].sort((p, q) => p.from - q.from)[0], [...others].sort((p, q) => q.to - p.to)[0]];
      const start = first !== undefined && first.from === from ? first.a : placeOf(from);
      const end = last !== undefined && last.to === to ? last.b : (toNow.at[to - 1] ?? -1) + 1;
      for (let k = start; k < end; k++) gone.add(k);
      const [i, j] = [sideOf(toTheirs, from, "start"), sideOf(toTheirs, to, "end")];
      lay(start, i, j);
      continue;
    }
    let at = -1;
    for (let p = t.from; p < t.to; p++) {
      const k = toNow.at[p] ?? -1;
      if (k < 0) continue;
      gone.add(k);
      if (at < 0) at = k;
    }
    if (at < 0) {
      at = placeOf(t.from);
      const there = toNow.edits.find((n) => n.from === n.to && n.from === t.from && t.from === t.to);
      if (there !== undefined && t.b > t.a) beside = true;
    }
    lay(at, t.a, t.b);
  }
  // Words that `theirs` decided to keep, and `now` to take out.
  for (const n of toNow.edits)
    for (let i = n.from; i < n.to; i++) {
      const from = i;
      while (i < n.to && (toTheirs.at[i] ?? -1) >= 0 && decided(i)) i++;
      if (i === from) continue;
      clashes++;
      if (prefer === "theirs") lay(n.a, toTheirs.at[from] ?? 0, (toTheirs.at[i - 1] ?? 0) + 1);
    }
  return { gone, put, clashes, beside };
}

/** Where a place of the first row lies in the second, an edit there taken in whole. */
function sideOf(d: Diff, p: number, side: "start" | "end"): number {
  for (const e of d.edits) if (e.from <= p && p <= e.to) return side === "start" ? (p === e.from ? e.a : e.a) : e.b;
  if (side === "start") return (d.at[p] ?? -1) >= 0 ? (d.at[p] ?? 0) : (d.at[p - 1] ?? -1) + 1;
  return (d.at[p - 1] ?? -1) + 1;
}

/** The elements an atom stands in, but revisions; and the revisions. */
export const boxesOf = (a: Atom): readonly Wrap[] => a.chain.filter((w) => w.rev === null);
export const revsOf = (a: Atom): readonly Wrap[] => a.chain.filter((w) => w.rev !== null);
export const revsKey = (a: Atom): string => revsOf(a).map((w) => [w.rev?.kind, w.rev?.author, w.rev?.date].join("\u0001")).join("\u0002");

/** The tokens of every paragraph in an element, one after the other, deleted words too. */
export function tokensIn(n: Named, el: number): Token[] {
  const out: Token[] = [];
  const last = n.t.pair[el] ?? el;
  for (let i = el; i <= last; i++) if (n.name[i] === "w:p") out.push(...rowOf(atomsOf(n, i, "x"), (a) => a.key).tokens);
  return out;
}
