// The word-level diff of a replacement (doc.edit): only the tokens that differ become a deletion and an insertion,
// and an unchanged one keeps the document's own characters. A token is a word (words.ts), a ⟦…⟧ token, a tab (⇥), a
// line break (↵), a paragraph break, a run of spaces, or one punctuation mark.
import type { Mark } from "@agentic-office/contracts";
import { foldMap } from "@agentic-office/contracts/fold";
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
const TOKEN = new RegExp(`⟦[^⟦⟧]*⟧|[⇥↵￿]|\\s+|${WORD_SOURCE}|\\.\\.\\.|\\S`, "gu");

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
}
/** A piece of new text: the marks the line shows and drops, or null for the formatting of what it replaces. */
export interface NewRun {
  readonly text: string;
  readonly marks: readonly Mark[] | null;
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

function equalFn(exact: boolean): (a: string, b: string) => boolean {
  if (exact) return (a, b) => a === b;
  return (a, b) => a === b || (!isAtom(a) && !isAtom(b) && foldMap(a).folded === foldMap(b).folded);
}

/**
 * The longest common subsequence's pairs (i in a, j in b), in order. `atoms`: a kept ⟦…⟧ outweighs every word, so an
 * object both texts hold is paired before any word is.
 */
function lcsPairs(
  a: readonly Token[],
  b: readonly Token[],
  eq: (x: string, y: string) => boolean,
  atoms = false,
): [number, number][] {
  const n = a.length;
  const m = b.length;
  const atomWeight = atoms ? Math.min(n, m) + 1 : 1;
  const weight = (i: number, j: number): number => {
    const x = a[i]?.text ?? "";
    if (!eq(x, b[j]?.text ?? "")) return 0;
    return isAtom(x) ? atomWeight : 1;
  };
  const table = new Uint32Array((n + 1) * (m + 1));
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
  eq: (x: string, y: string) => boolean,
): [number, number][] {
  if (a.length * b.length > MAX_CELLS) return headTail(a, b, eq);
  const plain = lcsPairs(a, b, eq);
  if (!strandedAtoms(a, b, plain)) return plain;
  const kept = lcsPairs(a, b, eq, true);
  return atomsAttached(a, b, kept) ? kept : plain;
}

/** The common head and tail only: the fallback for a span too long to diff word by word. */
function headTail(
  a: readonly Token[],
  b: readonly Token[],
  eq: (x: string, y: string) => boolean,
): [number, number][] {
  const out: [number, number][] = [];
  let h = 0;
  while (h < a.length && h < b.length && eq(a[h]?.text ?? "", b[h]?.text ?? "")) out.push([h, h++]);
  const tail: [number, number][] = [];
  for (
    let i = a.length - 1, j = b.length - 1;
    i >= h && j >= h && eq(a[i]?.text ?? "", b[j]?.text ?? "");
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

/** A kept stretch between two changes with fewer words than this is part of one changed phrase (phrasesJoined). */
const PHRASE_GAP = 3;
/** What a phrase is never retyped across: an object, a line break or a paragraph break. */
const FIXED = (t: string): boolean => isAtom(t) || t === "↵" || t === "￿";

/** A span of text: offsets from..to. */
export interface Span {
  readonly from: number;
  readonly to: number;
}
/**
 * Whether a phrase may be retyped over `doc`, the block's text from the start of the change it joins to the end of the
 * change after the kept stretch `given` (offsets in the replacement): the document's own test (phrase-span.ts).
 */
export type Joinable = (doc: Span, given: Span) => boolean;

/**
 * The pairs less each kept stretch that has a change before and after it, fewer than PHRASE_GAP words and nothing
 * FIXED, where `joinable` lets the phrase be retyped: changed words close together in one phrase become one deletion
 * and one insertion of that phrase, as a person retypes it, not a word-by-word patchwork. A default for tracked
 * changes; without it a change is tracked word by word.
 */
function phrasesJoined(
  pairs: readonly [number, number][],
  a: readonly Token[],
  b: readonly Token[],
  base: number,
  joinable: Joinable,
): [number, number][] {
  const out: [number, number][] = [];
  const next = (x: number): boolean => {
    const [p, q] = [pairs[x], pairs[x + 1]];
    return p !== undefined && q !== undefined && q[0] === p[0] + 1 && q[1] === p[1] + 1;
  };
  const end = (t: Token | undefined): number => (t === undefined ? 0 : t.at + t.text.length);
  let k = 0;
  while (k < pairs.length) {
    let e = k;
    while (next(e)) e++;
    const [i0, j0] = pairs[k] ?? [0, 0];
    const [i1, j1] = pairs[e] ?? [0, 0];
    const [pi, pj] = pairs[k - 1] ?? [-1, -1];
    const [ni, nj] = pairs[e + 1] ?? [a.length, b.length];
    const run = a.slice(i0, i1 + 1).map((t) => t.text);
    // The joined change starts after the last pair kept, so a chain of joins is tested over all it retypes.
    const from = a[(out.at(-1)?.[0] ?? -1) + 1]?.at ?? 0;
    const inside =
      (i0 - pi > 1 || j0 - pj > 1) &&
      (ni - i1 > 1 || nj - j1 > 1) &&
      run.filter(isWord).length < PHRASE_GAP &&
      !run.some(FIXED) &&
      joinable(
        { from: base + from, to: base + end(a[ni - 1]) },
        { from: b[j0]?.at ?? 0, to: end(b[j1]) },
      );
    if (!inside) out.push(...pairs.slice(k, e + 1));
    k = e + 1;
  }
  return spaceEdgesKept(out, a, b);
}

/**
 * The pairs with the same run of spaces kept where both sides of a change begin or end with it: a retyped phrase
 * leaves the spaces around it as they were.
 */
function spaceEdgesKept(
  pairs: readonly [number, number][],
  a: readonly Token[],
  b: readonly Token[],
): [number, number][] {
  const same = (x: number, y: number): boolean =>
    SPACE.test(a[x]?.text ?? "") && a[x]?.text === b[y]?.text;
  const out: [number, number][] = [];
  let [s, t] = [0, 0];
  for (const [i, j] of [...pairs, [a.length, b.length] as const]) {
    if (s < i && t < j && same(s, t)) out.push([s++, t++]);
    if (s < i && t < j && same(i - 1, j - 1)) out.push([i - 1, j - 1]);
    if (i < a.length) out.push([i, j]);
    [s, t] = [i + 1, j + 1];
  }
  return out;
}

/**
 * The regions that turn `docText` (the span of the document, at offset `base` in its block) into `replace`, and the
 * words kept between them. Equal words are kept as the document has them; folding decides equality unless `exact`.
 * `joinable`: changed words close together go as one phrase where it allows (phrasesJoined), as a tracked change reads
 * best.
 */
export function wordDiff(
  docText: string,
  base: number,
  replace: string,
  exact: boolean,
  joinable: Joinable | null = null,
): { readonly regions: Region[]; readonly kept: Kept[] } {
  const a = tokenize(docText);
  const b = tokenize(replace);
  const eq = equalFn(exact);
  const whole = wordsWhole(pairsOf(a, b, eq), a, b);
  const joined = joinable === null ? whole : phrasesJoined(whole, a, b, base, joinable);
  const pairs = spacesJoined(joined, a, b);
  const out: Region[] = [];
  const kept: Kept[] = [];
  let i = 0;
  let j = 0;
  const flush = (ai: number, bj: number): void => {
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
    });
  };
  for (const [ai, bj] of pairs) {
    flush(ai, bj);
    const doc = a[ai];
    const given = b[bj];
    if (doc !== undefined && given !== undefined)
      kept.push({ doc: base + doc.at, given: given.at, docText: doc.text, givenText: given.text });
    i = ai + 1;
    j = bj + 1;
  }
  flush(a.length, b.length);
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
