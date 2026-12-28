// A paragraph's words in three versions made one. Each version is a row of tokens: a word, a space, a sign, a field
// whole, an object. Which changes of the two stand beside each other is the rule of every format (threeway/words.ts);
// here it is told by tokens, so that what is the same in a changed word keeps its run. A token has its state beside its
// words, the tracked changes and the link it stands in: where `theirs` changed that alone, the token of `now` takes it.
import { atomsOf, isResult, type Atom, type Wrap } from "../bring/atoms.ts";
import { diffOf as diffBy, editsOf, stretchesOf, UNSPACED, type Diff, type Edit, type Span, type Stretch, type Word } from "../threeway/index.ts";
import type { Named } from "../wml/index.ts";
import { olderAt, type Filled, type wholeAt } from "./controls.ts";

type Mark = Extract<Atom, { k: "mark" }>;
export interface Token {
  /** What it reads: two tokens with one are the same word. */
  readonly key: string;
  readonly atoms: readonly Atom[];
  /** The marks before it, a bookmark's or a comment's, which read as nothing. */
  readonly marks: readonly Atom[];
  /** A field of a form, which is one word whatever it holds. */
  readonly field?: Filled;
}
export type { Diff } from "../threeway/index.ts";
export interface Row {
  readonly tokens: readonly Token[];
  /** The marks after the last token. */
  readonly tail: readonly Atom[];
}

const WORD = /[\p{L}\p{N}\p{M}_]/u;
const chainKey = (a: Atom): string => a.chain.map((w) => w.key).join("|");
const isMark = (a: Atom): a is Mark => a.k === "mark" || (a.k === "item" && a.key === "");

/** The end of a paragraph among the tokens of several. */
export const ENDS = "\u2029";
/** The paragraphs of a group as one row, each end but the last a token of its own. */
export function rowsOf(some: readonly { readonly atoms: readonly Atom[]; readonly end: Extract<Atom, { k: "split" }> }[], keyOf: Key, whole: Whole = () => null, older: ReadonlySet<string> = NONE): Row {
  const rows = some.map(({ atoms }) => rowOf(atoms, keyOf, whole, older));
  const tokens = rows.flatMap((r, k) => (k === rows.length - 1 ? r.tokens : [...r.tokens, { key: ENDS, atoms: [some[k]?.end as Atom], marks: r.tail }]));
  return { tokens, tail: rows.at(-1)?.tail ?? [] };
}

const NONE: ReadonlySet<string> = new Set();
type Whole = (a: Atom) => ReturnType<typeof wholeAt>;
type Key = (a: Extract<Atom, { k: "item" }>) => string | { readonly key: string; readonly field: Filled };
/**
 * A paragraph's atoms as tokens. `keyOf`: what an object or a note's mark is, so that another one reads otherwise;
 * `whole`: the control that begins at an atom, where it is one word; `older`: the names by which an older field is known.
 */
export function rowOf(atoms: readonly Atom[], keyOf: Key, whole: Whole = () => null, older: ReadonlySet<string> = NONE): Row {
  const tokens: Token[] = [];
  let marks: Atom[] = [];
  const add = (key: string, some: readonly Atom[], field: Filled | null = null): void => {
    tokens.push({ key, atoms: some, marks, ...(field === null ? {} : { field }) });
    marks = [];
  };
  for (let i = 0; i < atoms.length; ) {
    const a = atoms[i] as Atom;
    if (isMark(a)) {
      marks.push(a);
      i++;
      continue;
    }
    const control = whole(a);
    if (control !== null) {
      let to = i + 1;
      while (to < atoms.length && control.holds(atoms[to] as Atom)) to++;
      while (isMark(atoms[to - 1] as Atom)) to--;
      add(`⟦control ${control.name}⟧`, atoms.slice(i, to), control.field);
      i = to;
      continue;
    }
    const end = fieldEnd(atoms, i);
    if (end > i) {
      const some = atoms.slice(i, end);
      const form = olderAt(some, older);
      add(form?.key ?? fieldKey(some), some, form?.field ?? null);
      i = end;
      continue;
    }
    if (a.k !== "char") {
      const key = a.k === "item" ? keyOf(a) : "¶";
      if (typeof key === "string") add(key, [a]);
      else add(key.key, [a], key.field);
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

const weightOf = (key: string): number => (key === ENDS ? 20 : WORD.test(key) ? 2 + Math.min(key.length, 8) : key.startsWith("⟦") ? 6 : 1);
export const diffOf = (x: readonly Token[], y: readonly Token[]): Diff => diffBy(x, y, weightOf);

/** A field that shows words, as a number or a date, is read as they are. */
const SHOWS = /^⟦field [^:]*: *[^\s⟧]/u;
const kindOf = ({ key }: Token): Word["kind"] => (key === ENDS || /^[^\S\u00a0\u202f\u2007]+$/u.test(key) ? "space" : key.startsWith("⟦") && !SHOWS.test(key) ? "object" : UNSPACED.test(key) && key.length === 1 ? "sign" : "word");

const isStruck = (t: Token): boolean => t.atoms.length > 0 && t.atoms.every((a) => revsRound(t, a).some((w) => w.rev?.kind === "del" || w.rev?.kind === "moveFrom"));

/**
 * A row's words, each of the tokens that stand between two spaces, and by word the token it begins with, and the row's
 * length. What a pending change strikes is no word: it goes with what stands before it.
 */
function wordsIn(tokens: readonly Token[]): { readonly words: Word[]; readonly starts: number[] } {
  const words: { key: string; kind: Word["kind"] }[] = [];
  const starts: number[] = [];
  let before: Token | null = null;
  const alone = (t: Token | null): boolean => t === null || t.key.startsWith("⟦") || t.key === ENDS;
  tokens.forEach((t, i) => {
    const last = words.at(-1);
    const struck = isStruck(t);
    if (struck && last !== undefined) return;
    const kind = struck ? "space" : kindOf(t);
    // A field stands for itself; the end of a paragraph is no other space.
    if (last !== undefined && last.kind === kind && kind !== "sign" && kind !== "object" && !alone(t) && !alone(before)) last.key += `\u0000${t.key}`;
    else {
      words.push({ key: struck ? "" : t.key, kind });
      starts.push(i);
    }
    if (!struck) before = t;
  });
  return { words, starts: [...starts, tokens.length] };
}

/** Three rows of tokens against each other: what both others are of `base`, and the stretches that anybody changed. */
export interface Three {
  readonly toTheirs: Diff;
  readonly toNow: Diff;
  /** By their tokens. `quiet`: a clash of spaces alone, of which nobody is told. */
  readonly stretches: readonly (Stretch & { readonly quiet?: true })[];
}
export function threeOf(base: readonly Token[], theirs: readonly Token[], now: readonly Token[]): Three {
  const [B, T, N] = [wordsIn(base), wordsIn(theirs), wordsIn(now)];
  const by = ({ starts }: typeof B, [from, to]: Span): Span => [starts[from] ?? 0, starts[to] ?? 0];
  const state = (t: Token | undefined): string => (t === undefined ? "" : stateOf(t));
  /** Words that came or went with a space lie to either side of it: it is the one that tracked changes hold as they do the words. */
  const settled = (s: Stretch): Stretch => {
    const [[b, d], [t, u], [n, m]] = [s.base, s.theirs, s.now];
    const [came, gone] = s.by === "theirs" ? [b === d ? theirs.slice(t, u + 1) : [], t === u ? base.slice(b, d + 1) : []] : s.by === "now" ? [b === d ? now.slice(n, m + 1) : [], n === m ? base.slice(b, d + 1) : []] : [[], []];
    const row = came.length > 1 ? came : gone;
    const [first, last] = [row[0], row.at(-1)];
    const other = came.length > 1 ? base[b] : s.by === "theirs" ? theirs[t] : now[n];
    if (row.length < 2 || first?.key !== last?.key || other?.key !== first?.key || kindOf(first as Token) !== "space") return s;
    if (state(last) === state(other) || state(first) !== state(other)) return s;
    const on = ([p, q]: Span): Span => [p + 1, q + 1];
    return { ...s, base: on(s.base), theirs: on(s.theirs), now: on(s.now) };
  };
  // What is struck right beside a changed word is of the change: struck there, and written anew behind it.
  const ends = { base: 0, theirs: 0, now: 0 };
  const from = (row: readonly Token[], side: keyof typeof ends, [p, q]: Span): Span => {
    let [start, end] = [p, q];
    while (start > ends[side] && isStruck(row[start - 1] as Token)) start--;
    while (end < row.length && isStruck(row[end] as Token)) end++;
    ends[side] = end;
    return [start, end];
  };
  /** Where both sides set another space at one place, a line that one of them ended there is ended. */
  const ended = (s: Stretch): Stretch & { readonly quiet?: true } => {
    const [t, n] = [theirs.slice(...s.theirs), now.slice(...s.now)];
    const ends = (some: readonly Token[]): boolean => some.some((x) => x.key === ENDS);
    if (s.by !== "both" || [...t, ...n].some((x) => kindOf(x) !== "space") || !ends(t) || ends(n)) return s;
    return { ...s, by: "clash", wrote: "theirs", quiet: true };
  };
  const stretches = stretchesOf(B.words, T.words, N.words).map((s) => {
    const { base: b, theirs: t, now: n, ...how } = settled({ ...s, base: by(B, s.base), theirs: by(T, s.theirs), now: by(N, s.now) });
    return ended({ ...how, base: from(base, "base", b), theirs: from(theirs, "theirs", t), now: from(now, "now", n) });
  });
  const all = withStruck(stretches, base, theirs, now);
  const against = (row: readonly Token[], side: "theirs" | "now"): Diff => {
    const at = new Int32Array(base.length).fill(-1);
    let [i, j] = [0, 0];
    for (const s of all) {
      while (i < s.base[0]) at[i++] = j++;
      diffOf(base.slice(...s.base), row.slice(...s[side])).at.forEach((k, d) => {
        if (k >= 0) at[s.base[0] + d] = s[side][0] + k;
      });
      [i, j] = [s.base[1], s[side][1]];
    }
    while (i < base.length) at[i++] = j++;
    return { at, edits: editsOf(at, row.length) };
  };
  return { toTheirs: against(theirs, "theirs"), toNow: against(now, "now"), stretches: all };
}

/** `stretches` with those between them where the rows read alike, and differ in what is struck: one decided that. */
function withStruck(stretches: Three["stretches"], base: readonly Token[], theirs: readonly Token[], now: readonly Token[]): Three["stretches"] {
  const out: (Stretch & { readonly quiet?: true })[] = [];
  const keys = (some: readonly Token[]): string => some.map((t) => t.key).join("\u0001");
  let [b, t, n] = [0, 0, 0];
  const end: Stretch = { base: [base.length, base.length], theirs: [theirs.length, theirs.length], now: [now.length, now.length], by: "both", wrote: null };
  for (const s of [...stretches, end]) {
    const [x, y, z] = [base.slice(b, s.base[0]), theirs.slice(t, s.theirs[0]), now.slice(n, s.now[0])];
    if (keys(x) !== keys(y) || keys(x) !== keys(z)) {
      const [toT, toN] = [diffOf(x, y), diffOf(x, z)];
      const cuts = [0, ...x.flatMap((_, i) => ((toT.at[i] ?? -1) >= 0 && (toN.at[i] ?? -1) >= 0 ? [i, i + 1] : [])), x.length];
      let [j, k] = [0, 0];
      // Between two tokens that all three have, what one side has otherwise.
      for (let c = 0; c < cuts.length; c += 2) {
        const [from, to] = [cuts[c] ?? 0, cuts[c + 1] ?? x.length];
        const [toY, toZ] = [to < x.length ? (toT.at[to] ?? y.length) : y.length, to < x.length ? (toN.at[to] ?? z.length) : z.length];
        const [p, q, r] = [keys(x.slice(from, to)), keys(y.slice(j, toY)), keys(z.slice(k, toZ))];
        if (p !== q || p !== r) out.push({ base: [b + from, b + to], theirs: [t + j, t + toY], now: [n + k, n + toZ], by: q === r ? "both" : p === r ? "theirs" : "now", wrote: null });
        [j, k] = [toY + 1, toZ + 1];
      }
    }
    if (s !== end) out.push(s);
    [b, t, n] = [s.base[1], s.theirs[1], s.now[1]];
  }
  return out;
}

/** What becomes of `now`'s tokens: some go, and others come in before one, or after the last. */
export interface Plan {
  readonly gone: ReadonlySet<number>;
  /** By the token of `now` they come before: runs of `theirs`' tokens, each from one place there. */
  readonly put: Map<number, (readonly [number, number])[]>;
  /** By clash whose words stand. */
  readonly clashes: readonly ("theirs" | "now")[];
  /** The tokens of `now` that stand in a clash, as they are. */
  readonly held: ReadonlySet<number>;
}

/**
 * `theirs`' edits on `now`'s tokens. `takes`: whether an edit is asked for; `prefer`: whose words stand in a clash;
 * `turned`: whether `now` struck a token, or decided a change it is in, which meets an edit of it; `decided`: whether
 * `theirs` decided a change that a token of `base` is in so that its words stay.
 */
export function planOf(
  { toTheirs, toNow, stretches }: Three,
  rows: { readonly theirs: readonly Token[]; readonly now: readonly Token[] },
  prefer: "now" | "theirs",
  takes: (e: Edit) => boolean,
  turned: (token: number) => boolean,
  decided: (token: number) => boolean,
): Plan {
  const gone = new Set<number>();
  const put = new Map<number, (readonly [number, number])[]>();
  const clashes: ("theirs" | "now")[] = [];
  const held = new Set<number>();
  const lay = (at: number, a: number, b: number): void => {
    if (b > a) put.set(at, [...(put.get(at) ?? []), [a, b]]);
  };
  for (const s of stretches) {
    const own = toTheirs.edits.filter((e) => s.base[0] <= e.from && e.to <= s.base[1] && s.theirs[0] <= e.a && e.b <= s.theirs[1] && takes(e));
    if (own.length === 0 || s.by === "now" || s.by === "both") continue;
    if (s.by === "clash") {
      const stands = s.wrote ?? prefer;
      if (s.quiet !== true) clashes.push(stands);
      if (stands === "now") {
        for (let k = s.now[0]; k < s.now[1]; k++) held.add(k);
        continue;
      }
      // The whole stretch reads as `theirs` has it; what `now` has of that stays where it is.
      for (const e of diffOf(rows.now.slice(...s.now), rows.theirs.slice(...s.theirs)).edits) {
        for (let k = e.from; k < e.to; k++) gone.add(s.now[0] + k);
        lay(s.now[0] + e.from, s.theirs[0] + e.a, s.theirs[0] + e.b);
      }
      continue;
    }
    for (const e of own) {
      const there = Array.from({ length: e.to - e.from }, (_, k) => toNow.at[e.from + k] ?? -1).filter((k) => k >= 0);
      if (there.some(turned)) {
        clashes.push(prefer);
        if (prefer === "now") continue;
      }
      for (const k of there) gone.add(k);
      let at = e.from;
      while (at < s.base[1] && (toNow.at[at] ?? -1) < 0) at++;
      lay(at < s.base[1] ? (toNow.at[at] ?? s.now[1]) : s.now[1], e.a, e.b);
    }
  }
  // Words that `theirs` decided to keep, and `now` to take out.
  for (const n of toNow.edits) {
    const kept = Array.from({ length: n.to - n.from }, (_, k) => n.from + k).filter((i) => (toTheirs.at[i] ?? -1) >= 0);
    const [first, last] = [kept[0], kept.at(-1)];
    if (first === undefined || last === undefined || !kept.some(decided)) continue;
    clashes.push(prefer);
    if (prefer === "theirs") lay(n.a, toTheirs.at[first] ?? 0, (toTheirs.at[last] ?? 0) + 1);
  }
  return { gone, put, clashes, held };
}

/** The elements an atom stands in, but revisions; and the revisions. */
export const boxesOf = (a: Atom): readonly Wrap[] => a.chain.filter((w) => w.rev === null);
export const revsOf = (a: Atom): readonly Wrap[] => a.chain.filter((w) => w.rev !== null);
const keyOfRevs = (some: readonly Wrap[]): string => some.map((w) => [w.rev?.kind, w.rev?.author, w.rev?.date].join("\u0001")).join("\u0002");
export const revsKey = (a: Atom): string => keyOfRevs(revsOf(a));
/** The revisions that an atom of a token stands in with all of it: those inside a control are of what that holds. */
export const revsRound = ({ field }: Token, a: Atom): readonly Wrap[] => {
  const at = field?.wrap == null ? -1 : a.chain.findIndex((w) => w.key === field.wrap?.key);
  return (at < 0 ? a.chain : a.chain.slice(0, at)).filter((w) => w.rev !== null);
};
/** The revisions that a token stands in, as one text. */
export const stateOf = (t: Token): string => (t.atoms[0] === undefined ? "" : keyOfRevs(revsRound(t, t.atoms[0])));

/** The tokens of every paragraph in an element, one after the other, deleted words too. */
export function tokensIn(n: Named, el: number): Token[] {
  const out: Token[] = [];
  const last = n.t.pair[el] ?? el;
  for (let i = el; i <= last; i++) if (n.name[i] === "w:p") out.push(...rowOf(atomsOf(n, i, "x"), (a) => a.key).tokens);
  return out;
}
