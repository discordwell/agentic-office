// The word-level diff of a replacement (doc.edit): only the tokens that differ become a deletion and an insertion,
// and an unchanged one keeps the document's own characters. A token is a word (words.ts), a ⟦…⟧ token, a tab (⇥), a
// line break (↵), a paragraph break, a run of spaces, or one punctuation mark.
import type { Mark } from "@agentic-office/contracts";
import { foldMap } from "@agentic-office/contracts/fold";
import type { TypedSpan } from "@agentic-office/types";
import { TOKEN_SOURCE } from "@agentic-office/contracts/marks";
import { addedFitted, type Fit } from "./added-fit.ts";
import { deletedFitted, type Struck } from "./deleted-fit.ts";
import { isWord, WORD_SOURCE } from "./words.ts";

export interface Token {
  readonly text: string;
  /** Offset in the text it came from. */
  readonly at: number;
}

/**
 * The paragraph break of match text, U+FFFF, which no document's text holds: in expect, the end of the block and the
 * start of the next; in replace, a new one. A pilcrow is a punctuation mark. TOKEN spells it ￿.
 */
export { PARAGRAPH_BREAK } from "@agentic-office/contracts/marks";

// Three full stops are one token, as an ellipsis folds to them.
const TOKEN = new RegExp(`${TOKEN_SOURCE}|[⇥↵￿]|\\s+|${WORD_SOURCE}|\\.\\.\\.|\\S`, "gu");

export function tokenize(text: string): Token[] {
  return [...text.matchAll(TOKEN)].map((m) => ({ text: m[0], at: m.index }));
}

export const isAtom = (t: string): boolean => t.startsWith("⟦") && t.endsWith("⟧") && t.length > 1;

/** A token a reader counts as one word: a word, a ⟦…⟧ token, a tab or a line break. Spaces and punctuation are none. */
export const isCounted = (t: string): boolean => isWord(t) || isAtom(t) || t === "⇥" || t === "↵";

/** A change to the document's text: its characters from..to give way to `text`. */
export interface Region {
  readonly from: number;
  readonly to: number;
  readonly text: string;
  /** Where `text` starts in the replacement it came from. */
  readonly at?: number;
  /** `text` as the pieces the agent marked (marked.ts); absent: one run with what it replaces. */
  readonly runs?: readonly NewRun[];
  /** The words alone would put it later: it stands where the words kept beside it fit (added-fit.ts). */
  readonly slid?: true;
}
/** A piece of new text: the marks the line shows and drops, or null for the formatting of what it replaces. */
export interface NewRun {
  readonly text: string;
  readonly marks: readonly Mark[] | null;
  /** Which words it copies the run of (TypedSpan.side); absent: those it replaces, or those before it. */
  readonly side?: TypedSpan["side"];
}
/** A word the diff keeps: its offset and text in the block, and in the replacement. */
export interface Kept {
  readonly doc: number;
  readonly given: number;
  readonly docText: string;
  readonly givenText: string;
}

const SPACE = /^\s+$/u;

/** Above this many token pairs the diff keeps the common head and tail and replaces the middle whole. */
const MAX_CELLS = 4_000_000;

/**
 * Below this share of the counted words of its shorter side kept, a stretch of a replacement is rewritten, not edited:
 * one deletion and one insertion (stretchesRewritten). Both its old and its new words then change three in four or
 * more, while a list that grows around its kept nouns keeps most of its old words, and swapped figures or words a word
 * or two apart keep a third of either side or more.
 */
const STRETCH_KEEPS = 1 / 4;
/** Changes with fewer counted words kept between them than this are one stretch (stretchesRewritten). */
const STRETCH_GAP = 3;

/** A span of text: offsets from..to. */
export interface Span {
  readonly from: number;
  readonly to: number;
}
/**
 * Whether a rewritten stretch may be struck and typed whole over `doc`, its span in the block, as `given`, its span in
 * the replacement: the document's own test (rewrite-span.ts).
 */
export type Rewritable = (doc: Span, given: Span) => boolean;
type Pair = [number, number];
/** Whether token `i` of one text is the same word as token `j` of the other. */
type Same = (i: number, j: number) => boolean;

/**
 * A number for each token of both texts, the same where they are the same word: as they stand, or, unless `exact`, as
 * folding reads them. Each token is folded once: a pairing compares every one of a text with every one of the other.
 */
function numbered(texts: readonly (readonly Token[])[], exact: boolean): number[][] {
  const ids = new Map<string, number>();
  const id = ({ text }: Token): number => {
    const word = exact || isAtom(text) ? text : foldMap(text).folded;
    const had = ids.get(word) ?? ids.size;
    ids.set(word, had);
    return had;
  };
  return texts.map((tokens) => tokens.map(id));
}

/**
 * What keeping each token of `a` is worth, where a pairing holds at most `most` pairs: a counted token outweighs all
 * the letters kept, and a letter all the spaces, so the diff marks the fewest words, then the fewest letters. Of two
 * pairings that keep as many words, the one keeping the longer word wins, so a list that grows keeps its nouns and
 * types a short "and" again; spaces never decide which word is deleted and typed again.
 * `atoms`: a ⟦…⟧ outweighs all the rest, so an object both texts hold is paired before any word is.
 */
function keepWeights(a: readonly Token[], most: number, atoms: boolean): number[] {
  const letters = (t: string): number => (SPACE.test(t) ? 0 : [...t].length);
  const letter = most + 1;
  const counted = letter * (a.reduce((n, t) => n + letters(t.text), 0) + 1);
  const plain = a.map((t) =>
    SPACE.test(t.text) ? 1 : (isCounted(t.text) ? counted : 0) + letter * letters(t.text),
  );
  if (!atoms) return plain;
  const atom = plain.reduce((n, w) => n + w, 1);
  return a.map((t, i) => (isAtom(t.text) ? atom : (plain[i] ?? 0)));
}

/** The pairs (i in a, j in b), in order, of the common subsequence that keepWeights values most. */
function lcsPairs(
  a: readonly Token[],
  b: readonly Token[],
  same: Same,
  atoms = false,
): [number, number][] {
  const n = a.length;
  const m = b.length;
  const worth = keepWeights(a, Math.min(n, m), atoms);
  const weight = (i: number, j: number): number => (same(i, j) ? (worth[i] ?? 0) : 0);
  // Float64: the weights pass 2^32 on a long block, and stay exact integers to 2^53.
  const table = new Float64Array((n + 1) * (m + 1));
  const at = (i: number, j: number): number => table[i * (m + 1) + j] ?? 0;
  for (let i = n - 1; i >= 0; i--)
    for (let j = m - 1; j >= 0; j--) {
      const w = weight(i, j);
      table[i * (m + 1) + j] = Math.max(
        w === 0 ? 0 : at(i + 1, j + 1) + w,
        at(i + 1, j),
        at(i, j + 1),
      );
    }
  const out: [number, number][] = [];
  let i = 0;
  let j = 0;
  while (i < n && j < m) {
    const w = weight(i, j);
    if (w > 0 && at(i, j) === at(i + 1, j + 1) + w) {
      out.push([i, j]);
      i++;
      j++;
    } else if (at(i + 1, j) >= at(i, j + 1)) i++;
    else j++;
  }
  return out;
}

const isSpace = (t: Token | undefined): boolean => t === undefined || SPACE.test(t.text);

/** The ⟦…⟧ tokens of each text left unpaired, which a pairing on the longer common words can leave behind. */
function strandedAtoms(
  a: readonly Token[],
  b: readonly Token[],
  pairs: readonly [number, number][],
): boolean {
  const left = (ts: readonly Token[], side: 0 | 1): string[] => {
    const paired = new Set(pairs.map((p) => p[side]));
    return ts.flatMap((t, i) => (isAtom(t.text) && !paired.has(i) ? [t.text] : []));
  };
  const ours = left(a, 0);
  return left(b, 1).some((t) => ours.includes(t));
}

/** Each object paired keeps a word beside it on the same side in both texts: it stayed with its words, not moved. */
function atomsAttached(
  a: readonly Token[],
  b: readonly Token[],
  pairs: readonly [number, number][],
): boolean {
  const has = new Set(pairs.map(([i, j]) => `${i}|${j}`));
  // The first word on one side, past the spaces both texts pair, is paired too.
  const beside = (i: number, j: number, step: 1 | -1): boolean => {
    let [x, y] = [i + step, j + step];
    while (has.has(`${x}|${y}`) && isSpace(a[x])) [x, y] = [x + step, y + step];
    return has.has(`${x}|${y}`) && !isSpace(a[x]);
  };
  return pairs.every(([i, j]) => !isAtom(a[i]?.text ?? "") || beside(i, j, -1) || beside(i, j, 1));
}

/**
 * The pairs of the two texts: the longest common subsequence, or, when that leaves an object both hold unpaired, the
 * pairing that keeps every object with the word beside it, else a note mark such as [^1] reads as moved and is
 * refused. An object moved away from its words stays unpaired, which the folder refuses.
 */
function pairsOf(
  a: readonly Token[],
  b: readonly Token[],
  same: Same,
): [number, number][] {
  // A line nobody changed, as nearly every one of a save's: each word is its own pair.
  if (a.length === b.length && a.every((_, i) => same(i, i))) return a.map((_, i) => [i, i]);
  if (a.length * b.length > MAX_CELLS) return headTail(a, b, same);
  const plain = lcsPairs(a, b, same);
  if (!strandedAtoms(a, b, plain)) return plain;
  const kept = lcsPairs(a, b, same, true);
  return atomsAttached(a, b, kept) ? kept : plain;
}

/** The common head and tail only: the fallback for a span too long to diff word by word. */
function headTail(
  a: readonly Token[],
  b: readonly Token[],
  same: Same,
): [number, number][] {
  const out: [number, number][] = [];
  let h = 0;
  while (h < a.length && h < b.length && same(h, h)) out.push([h, h++]);
  const tail: [number, number][] = [];
  for (
    let i = a.length - 1, j = b.length - 1;
    i >= h && j >= h && same(i, j);
    i--, j--
  )
    tail.unshift([i, j]);
  return [...out, ...tail];
}

/**
 * The pairs less each run of spaces with a change on both sides: when neighbouring words all change, the space between
 * them is part of the change, as typing over the selected words in Word records one deletion and one insertion.
 * Inferred from Word's behaviour, not checked in Word.
 */
function spacesJoined(
  pairs: readonly [number, number][],
  a: readonly Token[],
  b: readonly Token[],
): [number, number][] {
  return pairs.filter(([i, j], k) => {
    if (!SPACE.test(a[i]?.text ?? "")) return true;
    const [pi, pj] = pairs[k - 1] ?? [-1, -1];
    const [ni, nj] = pairs[k + 1] ?? [a.length, b.length];
    return !((i - pi > 1 || j - pj > 1) && (ni - i > 1 || nj - j > 1));
  });
}

/**
 * The pairs with each kept space that has a change on both sides moved, where the same space ends or starts the words
 * one text alone adds or takes out beside it, to the far side of those words: the change is then on one side of the
 * space, and spacesJoined does not strike the space and type it again.
 */
function spacesOutside(
  pairs: readonly [number, number][],
  a: readonly Token[],
  b: readonly Token[],
): [number, number][] {
  return pairs.map(([i, j], k): [number, number] => {
    const [pi, pj] = pairs[k - 1] ?? [-1, -1];
    const [ni, nj] = pairs[k + 1] ?? [a.length, b.length];
    const space = a[i]?.text ?? "";
    const before = i - pi > 1 || j - pj > 1;
    const after = ni - i > 1 || nj - j > 1;
    if (!SPACE.test(space) || !before || !after) return [i, j];
    if (ni - i === 1 && b[nj - 1]?.text === b[j]?.text) return [i, nj - 1];
    if (nj - j === 1 && a[ni - 1]?.text === space) return [ni - 1, j];
    if (i - pi === 1 && b[pj + 1]?.text === b[j]?.text) return [i, pj + 1];
    if (j - pj === 1 && a[pi + 1]?.text === space) return [pi + 1, j];
    return [i, j];
  });
}

/** A token between a reader's words: a run of spaces, an object, a tab or a break. */
const apart = (t: Token | undefined): boolean =>
  t === undefined || SPACE.test(t.text) || isAtom(t.text) || /^[⇥↵￿]$/u.test(t.text);

/** A stop, comma, colon, semicolon, question or exclamation mark: changed beside a word, it leaves the word whole. */
const STOP = /^(?:[.,;:!?]|\.\.\.)$/u;

/**
 * The pairs less each kept word that touches a changed token of its own text with no space between, in either text,
 * until none does, but for a changed stop or comma: a retyped word shows whole, struck and inserted, as Word shows it,
 * never letters of one inside the other ("«DATE»" to "[DUE DATE]" is one deletion and one insertion, not "«" and "»"
 * around a kept "DATE"). A kept mark stays, as "(" and ")" around a changed word; an object is never
 * retyped.
 */
function wordsWhole(
  pairs: readonly [number, number][],
  a: readonly Token[],
  b: readonly Token[],
): [number, number][] {
  let kept = [...pairs];
  for (;;) {
    const [inA, inB] = [new Set(kept.map((p) => p[0])), new Set(kept.map((p) => p[1]))];
    const loose = (ts: readonly Token[], paired: ReadonlySet<number>, k: number): boolean =>
      [k - 1, k + 1].some(
        (x) =>
          x >= 0 &&
          x < ts.length &&
          !apart(ts[x]) &&
          !paired.has(x) &&
          !STOP.test(ts[x]?.text ?? ""),
      );
    const next = kept.filter(
      ([i, j]) => !isWord(a[i]?.text ?? "") || (!loose(a, inA, i) && !loose(b, inB, j)),
    );
    if (next.length === kept.length) return next;
    kept = next;
  }
}

const endOf = (t: Token | undefined): number => (t === undefined ? 0 : t.at + t.text.length);
const countIn = (ts: readonly Token[], from: number, to: number): number =>
  ts.slice(Math.max(from, 0), to).filter((t) => isCounted(t.text)).length;

/** The run kept from pair k to pair e paired instead with the same tokens at the far end of a one-sided change. */
function slideOver(
  p: readonly Pair[],
  k: number,
  e: number,
  a: readonly Token[],
  b: readonly Token[],
) {
  const at = (x: number): Pair => p[x] ?? (x < 0 ? [-1, -1] : [a.length, b.length]);
  const [[pi, pj], [i0, j0], [ie, je], [ni, nj]] = [at(k - 1), at(k), at(e), at(e + 1)];
  const len = e - k + 1;
  const same = (ts: readonly Token[], from: number, run: number): boolean =>
    Array.from({ length: len }, (_, t) => ts[from + t]?.text === ts[run + t]?.text).every(Boolean);
  const moved = (to: (t: number) => Pair): Pair[] => [
    ...p.slice(0, k),
    ...Array.from({ length: len }, (_, t) => to(t)),
    ...p.slice(e + 1),
  ];
  if (ni === ie + 1 && nj - je - 1 >= len && same(b, nj - len, j0))
    return moved((t) => [i0 + t, nj - len + t]);
  if (nj === je + 1 && ni - ie - 1 >= len && same(a, ni - len, i0))
    return moved((t) => [ni - len + t, j0 + t]);
  if (i0 === pi + 1 && j0 - pj - 1 >= len && same(b, pj + 1, j0))
    return moved((t) => [i0 + t, pj + 1 + t]);
  if (j0 === pj + 1 && i0 - pi - 1 >= len && same(a, pi + 1, i0))
    return moved((t) => [pi + 1 + t, j0 + t]);
  return null;
}

/**
 * Of two pairings that keep the same words and letters, the one with fewer changes: a run kept between two changes is
 * paired instead with the same tokens where words one text alone adds or takes out beside it end or start, so the two
 * changes are one, as words added in one place are one insertion; never where that leaves a kept word touching a
 * changed one (wordsWhole).
 */
function changesSlid(pairs: readonly Pair[], a: readonly Token[], b: readonly Token[]): Pair[] {
  let out = [...pairs];
  const gapAfter = (x: number): boolean => {
    const [i, j] = out[x] ?? [-1, -1];
    const [ni, nj] = out[x + 1] ?? [a.length, b.length];
    return ni - i > 1 || nj - j > 1;
  };
  for (let k = 0; k < out.length;) {
    let e = k;
    while (e < out.length - 1 && !gapAfter(e)) e++;
    const slid = gapAfter(k - 1) && gapAfter(e) ? slideOver(out, k, e, a, b) : null;
    if (slid !== null && wordsWhole(slid, a, b).length === slid.length) [out, k] = [slid, 0];
    else k = e + 1;
  }
  return out;
}

const SENTENCE_END = /^[.?!]$/u;

/** Whether pairs from..to keep a whole sentence: its words and the stops before and after it, none between changed. */
function sentenceKept(
  pairs: readonly Pair[],
  a: readonly Token[],
  from: number,
  to: number,
): boolean {
  let stop = false;
  let words = false;
  for (let x = from; x < to; x++) {
    const [[i, j], [pi, pj]] = [pairs[x] ?? [0, 0], pairs[x - 1] ?? [-2, -2]];
    if (i !== pi + 1 || j !== pj + 1) [stop, words] = [false, false];
    const t = a[i]?.text ?? "";
    if (SENTENCE_END.test(t)) {
      if (stop && words) return true;
      [stop, words] = [true, false];
    } else if (isCounted(t)) words = true;
  }
  return false;
}

/**
 * The pairs less those kept inside each rewritten stretch, as a person who rewrites a sentence strikes it whole and
 * types it whole. A stretch is changes of counted words, fewer than STRETCH_GAP counted words and no whole sentence
 * kept between one and the next; it is rewritten when it keeps under STRETCH_KEEPS of the counted words of its shorter
 * side and `rewritable` lets it be retyped.
 */
function stretchesRewritten(
  pairs: readonly Pair[],
  a: readonly Token[],
  b: readonly Token[],
  base: number,
  rewritable: Rewritable,
): Pair[] {
  const at = (x: number): Pair => pairs[x] ?? (x < 0 ? [-1, -1] : [a.length, b.length]);
  // Change k lies between pairs k - 1 and k.
  const changes = Array.from({ length: pairs.length + 1 }, (_, k) => k).filter((k) => {
    const [[pi, pj], [ni, nj]] = [at(k - 1), at(k)];
    return countIn(a, pi + 1, ni) > 0 || countIn(b, pj + 1, nj) > 0;
  });
  const kept = (from: number, to: number): number =>
    pairs.slice(from, to).filter(([i]) => isCounted(a[i]?.text ?? "")).length;
  const joins = (from: number, to: number): boolean =>
    kept(from, to) < STRETCH_GAP && !sentenceKept(pairs, a, from, to);
  const drop = new Set<number>();
  for (let s = 0; s < changes.length;) {
    let e = s;
    while (e + 1 < changes.length && joins(changes[e] ?? 0, changes[e + 1] ?? 0)) e++;
    const [k0, k1] = [changes[s] ?? 0, changes[e] ?? 0];
    const [[pi, pj], [ni, nj]] = [at(k0 - 1), at(k1)];
    const words = Math.min(countIn(a, pi + 1, ni), countIn(b, pj + 1, nj));
    const from = b[pj + 1]?.at ?? endOf(b.at(-1));
    const doc = { from: base + (a[pi + 1]?.at ?? 0), to: base + endOf(a[ni - 1]) };
    const given = { from, to: nj > pj + 1 ? endOf(b[nj - 1]) : from };
    if (e > s && kept(k0, k1) < STRETCH_KEEPS * words && rewritable(doc, given))
      for (let x = k0; x < k1; x++) drop.add(x);
    s = e + 1;
  }
  return pairs.filter((_, x) => !drop.has(x));
}

/**
 * The regions that turn `docText` (the span of the document, at offset `base` in its block) into `replace`, and the
 * words kept between them. Equal words are kept as the document has them; folding decides equality unless `exact`.
 * A word kept between two changes leaves them two changes, in both modes, but inside a stretch `rewritable` lets
 * stretchesRewritten strike and type whole. `fit` tells which of like words are the new ones (added-fit.ts), `struck`
 * which are the ones taken out (deleted-fit.ts).
 */
export function wordDiff(
  docText: string,
  base: number,
  replace: string,
  exact: boolean,
  rewritable: Rewritable | null = null,
  fit: Fit | null = null,
  struck: Struck | null = null,
): { readonly regions: Region[]; readonly kept: Kept[] } {
  const a = tokenize(docText);
  const b = tokenize(replace);
  const [was = [], now = []] = numbered([a, b], exact);
  const slid = changesSlid(wordsWhole(pairsOf(a, b, (i, j) => was[i] === now[j]), a, b), a, b);
  const whole = rewritable === null ? slid : stretchesRewritten(slid, a, b, base, rewritable);
  const joined = spacesJoined(spacesOutside(whole, a, b), a, b);
  const areWhole = (p: readonly Pair[]): boolean => wordsWhole([...p], a, b).length === p.length;
  const { pairs: fitted, slid: moved } =
    fit === null ? { pairs: joined, slid: null } : addedFitted(joined, a, b, fit, areWhole);
  const pairs = struck === null ? fitted : deletedFitted(fitted, a, b, base, struck, areWhole);
  const out: Region[] = [];
  const kept: Kept[] = [];
  let i = 0;
  let j = 0;
  const flush = (ai: number, bj: number, k: number): void => {
    if (ai === i && bj === j) return;
    const from = base + (a[i]?.at ?? docText.length);
    const to = base + (ai < a.length ? (a[ai]?.at ?? docText.length) : docText.length);
    out.push({
      from,
      to,
      text: b
        .slice(j, bj)
        .map((t) => t.text)
        .join(""),
      at: b[j]?.at ?? replace.length,
      ...(moved?.has(k) === true ? { slid: true as const } : {}),
    });
  };
  for (const [k, [ai, bj]] of pairs.entries()) {
    flush(ai, bj, k);
    const doc = a[ai];
    const given = b[bj];
    if (doc !== undefined && given !== undefined)
      kept.push({ doc: base + doc.at, given: given.at, docText: doc.text, givenText: given.text });
    i = ai + 1;
    j = bj + 1;
  }
  flush(a.length, b.length, pairs.length);
  return { regions: out, kept };
}

export function wordRegions(
  docText: string,
  base: number,
  replace: string,
  exact: boolean,
): Region[] {
  return wordDiff(docText, base, replace, exact).regions;
}

/** The text after the regions, which are sorted and do not overlap. */
export function applyRegions(text: string, regions: readonly Region[]): string {
  let out = "";
  let at = 0;
  for (const r of regions) {
    out += text.slice(at, r.from) + r.text;
    at = r.to;
  }
  return out + text.slice(at);
}
