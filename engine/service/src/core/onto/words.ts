// A paragraph's words in three versions made one. Each version is a row of tokens: a word, a space, a sign, a field
// whole, an object. Which changes of the two stand beside each other is the rule of every format (threeway/words.ts);
// here it is told by tokens, so that what is the same in a changed word keeps its run. A token has its state beside its
// words, the tracked changes and the link it stands in: where `theirs` changed that alone, the token of `now` takes it.
import { atomsOf, isResult, type Atom, type Wrap } from "../bring/atoms.ts";
import { diffOf as diffBy, editsOf, PARAGRAPH, stretchesOf, UNSPACED, type Diff, type Edit, type Placed, type Span, type Stretch, type Word } from "../threeway/index.ts";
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
  /** Where `key` says more than what it reads, what it reads. */
  readonly reads?: string;
  /** The control for words that it stands in. */
  readonly place?: string;
}
export type { Diff } from "../threeway/index.ts";
export interface Row {
  readonly tokens: readonly Token[];
  /** The marks after the last token. */
  readonly tail: readonly Atom[];
}

const WORD = /[\p{L}\p{N}\p{M}_]/u;
/** What an atom stands in: a word cut into two runs that one author struck at once is one word. */
const chainKey = (a: Atom): string => a.chain.map((w) => (w.rev === null ? w.key : revKey(w))).join("|");
/** Where a word may be parted at the end of a line: it shows nowhere else, and programs drop it. */
const SOFT_HYPHEN = "\u00ad";
export const isSoft = (a: Atom): boolean => (a.k === "item" && a.key === SOFT_HYPHEN) || (a.k === "char" && a.ch === SOFT_HYPHEN);
const isMark = (a: Atom): a is Mark => a.k === "mark" || (a.k === "item" && a.key === "") || isSoft(a);

/** The end of a paragraph among the tokens of several. */
export const ENDS: string = PARAGRAPH;
/** The paragraphs of a group as one row, each end but the last a token of its own. */
export function rowsOf(some: readonly { readonly atoms: readonly Atom[]; readonly end: Extract<Atom, { k: "split" }> }[], keyOf: Key, whole: Whole = () => null, older: ReadonlySet<string> = NONE, placeOf: (a: Atom) => string = () => ""): Row {
  const rows = some.map(({ atoms }) => rowOf(atoms, keyOf, whole, older, placeOf));
  const tokens = rows.flatMap((r, k) => (k === rows.length - 1 ? r.tokens : [...r.tokens, { key: ENDS, atoms: [some[k]?.end as Atom], marks: r.tail }]));
  return { tokens, tail: rows.at(-1)?.tail ?? [] };
}

const PLACED_TAB = /^<w:ptab\b([^>]*?)\/?>/u;
const NONE: ReadonlySet<string> = new Set();
type Whole = (a: Atom) => ReturnType<typeof wholeAt>;
type Key = (a: Extract<Atom, { k: "item" }>) => string | { readonly key: string; readonly field: Filled };
/**
 * A paragraph's atoms as tokens. `keyOf`: what an object or a note's mark is, so that another one reads otherwise;
 * `whole`: the control that begins at an atom, where it is one word; `older`: the names by which an older field is known;
 * `placeOf`: the control that an atom stands in, the words of which are the same words only there.
 */
export function rowOf(atoms: readonly Atom[], keyOf: Key, whole: Whole = () => null, older: ReadonlySet<string> = NONE, placeOf: (a: Atom) => string = () => ""): Row {
  const tokens: Token[] = [];
  let marks: Atom[] = [];
  const add = (key: string, some: readonly Atom[], field: Filled | null = null): void => {
    const place = some[0] === undefined || field?.wrap != null ? "" : placeOf(some[0]);
    tokens.push({ key: place === "" ? key : `\u0006${place}\u0006${key}`, atoms: some, marks, ...(field === null ? {} : { field }), ...(place === "" ? {} : { reads: key, place }) });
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
      const place = a.k === "item" ? PLACED_TAB.exec(a.xml)?.[1] : undefined;
      if (place !== undefined) {
        // A tab to a place on the line is another one than a tab to another place, though both read as a tab.
        tokens.push({ key: `\t${place}`, reads: "\t", atoms: [a], marks });
        marks = [];
      } else if (typeof key === "string") add(key, [a]);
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

const weightOf = (key: string): number => weightAlone(key.replace(/^(?:[\u0004\u0005]|\u0006[^\u0006]*\u0006)+/u, ""));
const weightAlone = (key: string): number => (key === ENDS ? 20 : WORD.test(key) ? 2 + Math.min(key.length, 8) : key.startsWith("⟦") ? 6 : 1);
export const diffOf = (x: readonly Token[], y: readonly Token[]): Diff => diffBy(x, y, weightOf);

/** A field that shows words, as a number or a date, is read as they are. */
const SHOWS = /^⟦field [^:]*: *[^\s⟧]/u;
const readsAs = (t: Token): string => t.reads ?? t.key;
const kindOf = (t: Token): Word["kind"] => kindOfKey(readsAs(t));
const kindOfKey = (key: string): Word["kind"] => (key === ENDS || /^[^\S\u00a0\u202f\u2007]+$/u.test(key) ? "space" : key.startsWith("⟦") && !SHOWS.test(key) ? "object" : UNSPACED.test(key) && key.length === 1 ? "sign" : "word");

const isStruck = (t: Token): boolean => t.atoms.length > 0 && t.atoms.every((a) => revsRound(t, a).some((w) => w.rev?.kind === "del" || w.rev?.kind === "moveFrom"));

/**
 * A row's words, each of the tokens that stand between two spaces, and by word the token it begins with, and the row's
 * length. What a pending change strikes is no word: it goes with what stands before it. `joined`: the tokens that began a
 * paragraph in `base` and begin none here; the words before and behind are two, with nothing between them.
 */
function wordsIn(tokens: readonly Token[], joined: ReadonlySet<number> = NOWHERE): { readonly words: Word[]; readonly starts: number[] } {
  const words: { key: string; kind: Word["kind"]; place: string; text: string }[] = [];
  const starts: number[] = [];
  let before: Token | null = null;
  const alone = (t: Token | null): boolean => t === null || readsAs(t).startsWith("⟦") || t.key === ENDS;
  tokens.forEach((t, i) => {
    const last = words.at(-1);
    const struck = isStruck(t);
    if (struck && last !== undefined) return;
    const kind = struck ? "space" : kindOf(t);
    // A field stands for itself; the end of a paragraph is no other space.
    const place = t.place ?? "";
    if (joined.has(i)) {
      words.push({ key: "", kind: "space", place, text: "" });
      starts.push(i);
      before = null;
    }
    if (last !== undefined && last.kind === kind && last.place === place && kind !== "sign" && kind !== "object" && !alone(t) && !alone(before)) {
      last.key += `\u0000${kind === "space" ? readsAs(t) : t.key}`;
      last.text += readsAs(t);
    } else {
      words.push({ key: struck ? "" : kind === "space" ? readsAs(t) : t.key, kind, place, text: struck ? "" : readsAs(t) });
      starts.push(i);
    }
    if (!struck) before = t;
  });
  return { words, starts: [...starts, tokens.length] };
}

/**
 * Rows in which one word is in the same pieces wherever it stands: one that a pending change, or a mark, has in several in
 * one file is one word still. So what Word's spell checker, a comment or a bookmark set within a word parts it for nobody.
 */
export function cutAlike(rows: readonly Row[]): Row[] {
  const isWord = (t: Token): boolean => t.field === undefined && WORD.test(readsAs(t)) && t.atoms.every((a) => a.k === "char");
  /** The tokens from `i` on that read as one word. */
  const wordAt = (tokens: readonly Token[], i: number): readonly Token[] => {
    let to = i;
    while (to < tokens.length && isWord(tokens[to] as Token) && tokens[to]?.place === tokens[i]?.place) to++;
    return tokens.slice(i, to);
  };
  const reads = (some: readonly Token[]): string => some.map(readsAs).join("");
  const cuts = new Map<string, Set<number>>();
  for (const { tokens } of rows)
    for (let i = 0; i < tokens.length; i++) {
      const some = wordAt(tokens, i);
      if (some.length > 1 && some.some((t, k) => stateOf(t) !== "" || (k > 0 && t.marks.length > 0))) {
        const own = cuts.get(reads(some)) ?? new Set<number>();
        cuts.set(reads(some), own);
        some.reduce((sum, t) => (own.add(sum), sum + t.atoms.length), 0);
      }
      i += Math.max(0, some.length - 1);
    }
  // A word in which somebody pressed Enter is in two pieces there, and is cut where it is whole.
  for (const { tokens } of rows)
    tokens.forEach((t, i) => {
      if (t.key !== ENDS) return;
      let from = i;
      while (from > 0 && isWord(tokens[from - 1] as Token) && tokens[from - 1]?.place === tokens[i - 1]?.place) from--;
      const [left, right] = [tokens.slice(from, i), wordAt(tokens, i + 1)];
      if (left.length === 0 || right.length === 0) return;
      const own = cuts.get(reads([...left, ...right])) ?? new Set<number>();
      cuts.set(reads([...left, ...right]), own);
      [...left, ...right].reduce((sum, x) => (own.add(sum), sum + x.atoms.length), 0);
    });
  if (cuts.size === 0) return [...rows];
  return rows.map(({ tokens, tail }) => {
    const out: Token[] = [];
    for (let i = 0; i < tokens.length; i++) {
      const some = wordAt(tokens, i);
      const own = some.length === 0 ? undefined : cuts.get(reads(some));
      if (own === undefined) {
        out.push(...(some.length === 0 ? [tokens[i] as Token] : some));
        i += Math.max(0, some.length - 1);
        continue;
      }
      let start = 0;
      for (const t of some) {
        const at = [0, ...[...own].map((x) => x - start).filter((x) => x > 0 && x < t.atoms.length).sort((x, y) => x - y), t.atoms.length];
        start += t.atoms.length;
        at.slice(1).forEach((to, k) => {
          const atoms = t.atoms.slice(at[k], to);
          const piece = atoms.map((a) => (a.k === "char" ? a.ch : "")).join("");
          out.push(at.length === 2 ? t : { ...t, atoms, marks: k === 0 ? t.marks : [], key: `${t.key.slice(0, t.key.length - readsAs(t).length)}${piece}`, ...(t.reads === undefined ? {} : { reads: piece }) });
        });
      }
      i += some.length - 1;
    }
    return { tokens: out, tail };
  });
}

/** Three rows of tokens against each other: what both others are of `base`, and the stretches that anybody changed. */
export interface Three {
  readonly toTheirs: Diff;
  readonly toNow: Diff;
  /** By their tokens. `quiet`: a clash of spaces alone, of which nobody is told. */
  readonly stretches: readonly (Stretch & { readonly quiet?: true })[];
}
export function threeOf(base: readonly Token[], theirs: readonly Token[], now: readonly Token[]): Three {
  const waits = [base, theirs, now].some((row) => row.some((t) => t.atoms.some((a) => revsRound(t, a).length > 0)));
  return waits ? threeByMarks(base, theirs, now) : threeByWords(base, theirs, now);
}

/** Where changes wait in a line, they say which word is which: the words tell only what is a clash. */
function threeByMarks(base: readonly Token[], theirsIs: readonly Token[], nowIs: readonly Token[]): Three {
  const [theirs, now] = [placedIn(base, theirsIs), placedIn(base, nowIs)];
  const [toTheirs, toNow] = [diffOf(placedIn(theirsIs, base), theirs), diffOf(placedIn(nowIs, base), now)];
  const sides = [[theirs, toTheirs.at], [now, toNow.at]] as const;
  const [B, T, N] = [wordsIn(base), wordsIn(theirs), wordsIn(now)];
  /** Whether a side has a word of `base` still, in the state it had or waiting. */
  const has = ([row, at]: (typeof sides)[number], i: number): boolean => {
    const to = row[at[i] ?? -1];
    return to !== undefined && (isStruck(base[i] as Token) || !isStruck(to));
  };
  const placed = (side: (typeof sides)[number], as: typeof B): Placed => {
    const wordAt = new Map(as.words.map((_, w) => [as.starts[w] ?? -1, w] as const));
    return (word) => {
      const [from, to] = [B.starts[word] ?? 0, B.starts[word + 1] ?? 0];
      const live = Array.from({ length: to - from }, (_, k) => from + k).filter((i) => !isStruck(base[i] as Token));
      const v = live.every((i) => has(side, i)) ? (wordAt.get(side[1][live[0] ?? -1] ?? -1) ?? -1) : -1;
      return v >= 0 && as.words[v]?.key === B.words[word]?.key ? v : -1;
    };
  };
  const put = ([, at]: (typeof sides)[number], length: number, i: number): Span => {
    let [before, after] = [i - 1, i];
    while (before >= 0 && (at[before] ?? -1) < 0) before--;
    while (after < base.length && (at[after] ?? -1) < 0) after++;
    return [before < 0 ? 0 : (at[before] ?? 0) + 1, after < base.length ? (at[after] ?? length) : length];
  };
  const isOther = (side: (typeof sides)[number], i: number): boolean => !has(side, i);
  type Told = Three["stretches"][number];
  const across = (from: number, to: number): Pick<Told, "base" | "theirs" | "now"> => {
    let [p, q] = [from, to];
    /** What a side put in before a word of `base`. */
    const comes = (i: number): boolean => i >= 0 && i <= base.length && sides.some((side, k) => ((span) => span[1] > span[0])(put(side, k === 0 ? theirs.length : now.length, i)));
    const isSpace = (i: number): boolean => base[i] !== undefined && kindOf(base[i] as Token) === "space";
    const together = (i: number, j: number): boolean => (base[i]?.place ?? "") === (base[j]?.place ?? "");
    // With the space beside it, behind which a side put more, but not out of a field.
    while (p > 0 && (p === base.length || p === q || together(p - 1, p)) && (sides.some((side) => isOther(side, p - 1)) || (isSpace(p - 1) && comes(p - 1)))) p--;
    while (q < base.length && (q === p || together(q - 1, q)) && (sides.some((side) => isOther(side, q)) || (isSpace(q) && comes(q + 1)))) q++;
    const span = (side: (typeof sides)[number], length: number): Span => [put(side, length, p)[0], put(side, length, q)[1]];
    return { base: [p, q], theirs: span(sides[0], theirs.length), now: span(sides[1], now.length) };
  };
  const reading = (some: readonly Token[]): string => some.flatMap((t) => (isStruck(t) ? [] : [readsAs(t)])).join("\u0001");
  const told: Told[] = stretchesOf(B.words, T.words, N.words, { theirs: placed(sides[0], T), now: placed(sides[1], N) }).map((s) => ({ ...s, ...across(B.starts[s.base[0]] ?? 0, B.starts[s.base[1]] ?? 0) }));
  // What no word tells: another space, and words that wait struck and stand in no other file.
  const isTold = (i: number, gap: boolean): boolean => told.some(({ base: [p, q] }) => (gap ? p <= i && i <= q : p <= i && i < q));
  for (let i = 0; i <= base.length; i++) {
    const gap = sides.some((side, k) => ((span) => span[1] > span[0])(put(side, k === 0 ? theirs.length : now.length, i)) && (side[1][i] ?? 0) >= 0 && (i === 0 || (side[1][i - 1] ?? 0) >= 0));
    if ((gap && !isTold(i, true)) || (i < base.length && sides.some((side) => isOther(side, i)) && !isTold(i, false))) told.push({ ...across(i, i), by: "both", wrote: null });
  }
  const out: Told[] = [];
  for (const s of told.toSorted((a, b) => a.base[0] - b.base[0] || a.base[1] - b.base[1])) {
    const last = out.at(-1);
    // Those that touch are one change, and a clash with it where one of them is.
    const isApart = last !== undefined && s.base[0] === last.base[1] && last.theirs[1] <= s.theirs[0] && last.now[1] <= s.now[0] && (base[s.base[0] - 1]?.place ?? "") !== (base[s.base[0]]?.place ?? "");
    if (last !== undefined && s.base[0] <= last.base[1] && !isApart) {
      const [c, d] = [last, s].filter((x) => x.by === "clash");
      out[out.length - 1] = { base: [last.base[0], Math.max(last.base[1], s.base[1])], theirs: [last.theirs[0], Math.max(last.theirs[1], s.theirs[1])], now: [last.now[0], Math.max(last.now[1], s.now[1])], by: c === undefined ? last.by : "clash", wrote: c?.wrote ?? d?.wrote ?? null };
    } else out.push(s);
  }
  const stretches = out.map((s): Told => {
    const [x, y, z] = [reading(base.slice(...s.base)), reading(theirs.slice(...s.theirs)), reading(now.slice(...s.now))];
    const same = (row: readonly Token[], [p, q]: Span): boolean => q - p === s.base[1] - s.base[0] && row.slice(p, q).every((t, k) => t.key === base[s.base[0] + k]?.key && stateOf(t) === stateOf(base[s.base[0] + k] as Token));
    if (same(theirs, s.theirs)) return { ...s, by: "now", wrote: null };
    if (same(now, s.now)) return { ...s, by: "theirs", wrote: null };
    // One change that waits in `base`, which the two sides decided each their own way.
    const decided = (i: number, [row, at]: (typeof sides)[number]): string => {
      const to = row[at[i] ?? -1];
      return to === undefined ? "gone" : stateOf(to) === stateOf(base[i] as Token) ? "waits" : isStruck(to) ? "struck" : "stands";
    };
    for (let i = s.base[0]; i < s.base[1]; i++) {
      const [t, n] = sides.map((side) => decided(i, side)) as [string, string];
      if (stateOf(base[i] as Token) !== "" && t !== n && t !== "waits" && n !== "waits") return { ...s, by: "clash", wrote: null };
    }
    // Read alike, one of them waits: that of `now` stays. Where one side reads as `base` does, the other has changed it.
    if (y === z) return { ...s, by: x === y ? "theirs" : "both", wrote: null };
    if (x === z) return { ...s, by: "theirs", wrote: null };
    // Words typed anew as they were are a change all the same: what `now` did stays where it is beside it.
    if (x === y) return { ...s, by: "theirs", wrote: null };
    return { ...s, by: "clash", wrote: s.by === "clash" ? s.wrote : null };
  });
  return { toTheirs, toNow, stretches };
}

const NOWHERE: ReadonlySet<number> = new Set();
/**
 * Where a side made two paragraphs one, by its tokens: who typed at the end of the first or the beginning of the second
 * did nothing to that. Before a figure the two are one word, as it can go on the one that somebody typed.
 */
function joinedIn(base: readonly Token[], row: readonly Token[]): ReadonlySet<number> {
  if (!base.some((t) => t.key === ENDS)) return NOWHERE;
  const { at } = diffOf(base, row);
  const isWord = (t: Token | undefined): boolean => t !== undefined && kindOf(t) === "word" && t.place === undefined;
  return new Set(
    base.flatMap((t, i) => {
      const [before, after] = [at[i - 1] ?? -1, at[i + 1] ?? -1];
      if (t.key !== ENDS || (at[i] ?? -1) >= 0 || before < 0 || after !== before + 1 || !isWord(row[before]) || !isWord(row[after])) return [];
      const end = row.findIndex((x, k) => k > after && !isWord(x));
      return row.slice(after, end < 0 ? undefined : end).some((x) => /\p{N}/u.test(readsAs(x))) ? [] : [after];
    }),
  );
}

function threeByWords(base: readonly Token[], theirs: readonly Token[], now: readonly Token[]): Three {
  const [B, T, N] = [wordsIn(base), wordsIn(theirs, joinedIn(base, theirs)), wordsIn(now, joinedIn(base, now))];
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

/**
 * A row told against `base`, where changes wait in it that `base` has not. A phrase struck with another put in behind it
 * stands there twice, and one of the two is what `base` has: the struck one, and the other is new; or the other, which
 * only waits, as when somebody's first copy was joined with its changes tracked. What `base` has not says so in its key.
 */
function placedIn(base: readonly Token[], row: readonly Token[]): readonly Token[] {
  const known = new Set(base.flatMap((t) => t.atoms.flatMap((a) => revsRound(t, a).map(revKey))));
  const how = row.map((t): "in" | "out" | null => {
    const news = (t.atoms[0] === undefined ? [] : revsRound(t, t.atoms[0])).filter((w) => !known.has(revKey(w)));
    if (news.some((w) => w.rev?.kind === "del" || w.rev?.kind === "moveFrom")) return news.some((w) => w.rev?.kind === "ins") ? null : "out";
    return news.length > 0 ? "in" : null;
  });
  if (how.every((x) => x === null)) return row;
  const out = [...row];
  /** How much of `base` the row has without some of its tokens, and whether it then has all of `of`. */
  const kept = (less: ReadonlySet<number>, of: ReadonlySet<number>): { readonly weight: number; readonly all: boolean } => {
    const some = out.flatMap((t, k) => (less.has(k) ? [] : [{ t, k }]));
    const { at } = diffOf(base, some.map((x) => x.t));
    const found = new Set([...at].flatMap((j) => (j < 0 ? [] : [some[j]?.k])));
    return { weight: at.reduce((sum, k, i) => sum + (k < 0 ? 0 : weightOf(base[i]?.key ?? "")), 0), all: [...of].every((k) => found.has(k)) };
  };
  for (let from = 0; from < row.length; from++) {
    if (how[from] === null) continue;
    let to = from;
    while (to < row.length && how[to] !== null) to++;
    const which = (x: "in" | "out"): Set<number> => new Set(Array.from({ length: to - from }, (_, k) => from + k).filter((k) => how[k] === x));
    const [put, struck] = [which("in"), which("out")];
    const [asItWas, asItIs] = [kept(put, struck), kept(struck, put)];
    // Where either would do, what is put in is new, but for a phrase that `base` has word for word and the struck one not.
    const isNew = asItWas.weight > asItIs.weight || (asItWas.weight === asItIs.weight && !(struck.size > 0 && asItIs.all && !asItWas.all));
    for (const k of isNew ? put : struck) out[k] = { ...(out[k] as Token), reads: readsAs(out[k] as Token), key: `${isNew ? "\u0004" : "\u0005"}${(out[k] as Token).key}` };
    from = to;
  }
  return out;
}
const revKey = (w: Wrap): string => [w.rev?.kind, w.rev?.author, w.rev?.date].join("\u0001");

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
 * `theirs` decided a change that a token of `base` is in so that its words stay; `tracked`: what goes for a clash is
 * struck, and what `theirs` had struck there of `base` is not put beside it; `struckNew`: whether `theirs` struck a token.
 */
export function planOf(
  { toTheirs, toNow, stretches }: Three,
  rows: { readonly theirs: readonly Token[]; readonly now: readonly Token[] },
  prefer: "now" | "theirs",
  takes: (e: Edit) => boolean,
  turned: (token: number) => boolean,
  decided: (token: number) => boolean,
  tracked: boolean,
  struckNew: (token: number) => boolean,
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
    if (s.by === "now" || s.by === "both") continue;
    // Words that `theirs` only struck are its change too, and so is what it decided.
    const strikes = Array.from({ length: s.base[1] - s.base[0] }, (_, k) => toTheirs.at[s.base[0] + k] ?? -1).some((j) => j >= 0 && struckNew(j));
    const decides = Array.from({ length: s.base[1] - s.base[0] }, (_, k) => s.base[0] + k).some(decided);
    if (own.length === 0 && !(s.by === "clash" && (strikes || decides) && takes({ from: s.base[0], to: s.base[1], a: s.theirs[0], b: s.theirs[1] }))) continue;
    if (s.by === "clash") {
      const stands = s.wrote ?? prefer;
      if (s.quiet !== true) clashes.push(stands);
      // Words put into a phrase that only waits to go stand in it, and whoever decides that sees them.
      const waits = Array.from({ length: s.base[1] - s.base[0] }, (_, k) => rows.now[toNow.at[s.base[0] + k] ?? -1]);
      if (s.wrote === "theirs" && waits.length > 0 && waits.every((t) => t !== undefined) && waits.some((t) => isStruck(t as Token)) && own.every((e) => e.from === e.to)) {
        for (const e of own) lay(e.from < s.base[1] ? (toNow.at[e.from] ?? s.now[1]) : s.now[1], e.a, e.b);
        continue;
      }
      if (stands === "now") {
        for (let k = s.now[0]; k < s.now[1]; k++) held.add(k);
        continue;
      }
      // The whole stretch reads as `theirs` has it; what `now` has of that stays where it is, if it waits or stands alike.
      const alike = (some: readonly Token[]): Token[] => some.map((t) => ({ ...t, key: `${t.key}\u0001${stateOf(t)}` }));
      for (const e of diffOf(alike(rows.now.slice(...s.now)), alike(rows.theirs.slice(...s.theirs))).edits) {
        for (let k = e.from; k < e.to; k++) gone.add(s.now[0] + k);
        for (let j = e.a; j < e.b; j++) if (!(tracked && isStruck(rows.theirs[s.theirs[0] + j] as Token))) lay(s.now[0] + e.from, s.theirs[0] + j, s.theirs[0] + j + 1);
      }
      for (let k = s.now[0]; k < s.now[1]; k++) if (!gone.has(k)) held.add(k);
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
    if (first === undefined || last === undefined || !kept.some(decided) || stretches.some((s) => s.by === "clash" && s.base[0] <= first && last < s.base[1])) continue;
    clashes.push(prefer);
    if (prefer === "now") continue;
    lay(n.a, toTheirs.at[first] ?? 0, (toTheirs.at[last] ?? 0) + 1);
    // What `theirs` took out with the same decision goes, though `now` decided to keep it.
    for (const e of toTheirs.edits.filter((x) => x.to === first || x.from === last + 1))
      for (let i = e.from; i < e.to; i++) if ((toNow.at[i] ?? -1) >= 0 && turned(toNow.at[i] ?? -1)) gone.add(toNow.at[i] ?? -1);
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
export const stateOf = (t: Token): string =>
  isMixed(t) ? t.atoms.map(revsKey).filter((x, k, all) => x !== all[k - 1]).join("\u0003") : t.atoms[0] === undefined ? "" : keyOfRevs(revsRound(t, t.atoms[0]));
/** Whether some of a field stands in another tracked change than the rest: its number, struck and written anew. */
export const isMixed = ({ key, atoms }: Token): boolean => key.startsWith("⟦field ") && new Set(atoms.map(revsKey)).size > 1;

/** The tokens of every paragraph in an element, one after the other, deleted words too. */
export function tokensIn(n: Named, el: number): Token[] {
  const out: Token[] = [];
  const last = n.t.pair[el] ?? el;
  for (let i = el; i <= last; i++) if (n.name[i] === "w:p") out.push(...rowOf(atomsOf(n, i, "x"), (a) => a.key).tokens);
  return out;
}
