// The words a text change's receipt line shows: each changed stretch, with a word on each side when it is short, and
// a join of a cell's paragraphs as the kept paragraph's change and the paragraph it took out.
import { atomText, PARAGRAPH_BREAK } from "@agentic-office/contracts/marks";
import { align, unitsOf, type Alignment } from "../docx/diff/units.ts";

/** A changed stretch shorter than this, on either side, shows the word before and after it. */
const SHORT = 4;

const words = (a: Alignment["base"], from: number, to: number): string =>
  a.tokens
    .slice(from, to)
    .map((t) => t.text)
    .join("")
    .trim();

export interface Excerpt {
  readonly was: string;
  readonly now: string;
  /** A stretch the save struck whole and typed whole: one deletion and one insertion in the file (after.ts). */
  readonly whole?: true;
}
type Bounds = { b0: number; b1: number; n0: number; n1: number };

const isWord = (t: { readonly text: string } | undefined): boolean =>
  t !== undefined && t.text.trim() !== "";
const LETTER = /[\p{L}\p{N}]/u;

type Side = (a: Alignment, g: Bounds) => Bounds;
/** The bounds with the token before them, spaces passed over. */
const oneBefore: Side = (a, { b0, n0, ...end }) => {
  while (b0 > 0 && n0 > 0 && !isWord(a.base.tokens[b0 - 1])) [b0, n0] = [b0 - 1, n0 - 1];
  return b0 > 0 && n0 > 0 ? { b0: b0 - 1, n0: n0 - 1, ...end } : { b0, n0, ...end };
};
/** The bounds with the token after them, spaces passed over. */
const oneAfter: Side = (a, { b1, n1, ...start }) => {
  const [bs, ns] = [a.base.tokens, a.now.tokens];
  while (b1 < bs.length && n1 < ns.length && !isWord(bs[b1])) [b1, n1] = [b1 + 1, n1 + 1];
  return b1 < bs.length && n1 < ns.length
    ? { ...start, b1: b1 + 1, n1: n1 + 1 }
    : { ...start, b1, n1 };
};

/** Whether the base's tokens from `from` to `to` hold a word, not only marks. */
const worded = (a: Alignment, from: number, to: number): boolean =>
  a.base.tokens.slice(from, to).some((t) => LETTER.test(t.text));

/** The bounds widened on one side up to the next word, marks passed over; as they were where that side has none. */
function toWord(a: Alignment, g: Bounds, side: Side): Bounds {
  for (let [at, next] = [g, side(a, g)]; ; [at, next] = [next, side(a, next)]) {
    if (worded(a, next.b0, g.b0) || worded(a, g.b1, next.b1)) return next;
    if (next.b0 === at.b0 && next.b1 === at.b1) return g;
  }
}

/**
 * A change with a word on each side. Words added stand beside the nearest word before them, past a full stop or a
 * comma, or after them where none is before: a mark alone names no place.
 */
function beside(a: Alignment, g: Bounds): Bounds {
  if (g.b0 < g.b1) return oneAfter(a, oneBefore(a, g));
  const left = toWord(a, g, oneBefore);
  if (left.b0 === g.b0) return toWord(a, g, oneAfter);
  // The bracket that opens before that word and closes after it: "(twice)", not "twice)".
  const text = (k: number): string => a.base.tokens[k]?.text ?? "";
  const closed = a.base.tokens.slice(left.b0, g.b0).some((t) => /^[)\]]/u.test(t.text));
  return oneAfter(a, closed && /[([]$/u.test(text(left.b0 - 1)) ? oneBefore(a, left) : left);
}

// The words on each side are context, so their punctuation is not shown: "within 30 days", not "within 30 days.".
// A bracket whose pair the words hold stays: "[x]" was shown as "[x".
const bare = (s: string): string =>
  s.replace(/^["'“‘]+|[.,;:!?"'”’]+$/gu, "").replace(/^[([](?!.*[)\]])|(?<![([].*)[)\]]$/gu, "");

/** One change's words, widened by a word on each side when either side is short. */
function widened(a: Alignment, g: Bounds): Excerpt {
  const own = { was: words(a.base, g.b0, g.b1), now: words(a.now, g.n0, g.n1) };
  if (own.was.length >= SHORT && own.now.length >= SHORT) return own;
  const { b0, b1, n0, n1 } = beside(a, g);
  const [was, now] = [words(a.base, b0, b1), words(a.now, n0, n1)];
  // A change of marks alone, as a full stop added, shows them.
  return bare(was) === bare(now) ? { was, now } : { was: bare(was), now: bare(now) };
}

/** A text's note marks as the folder writes them: [^5]. */
export const withNoteMarks = (t: string): string =>
  t.replace(/⟦(?:fn|en) [^⟦⟧]*⟧/gu, (token) => atomText(token));

/** A paragraph break, a no-break space and a note mark as the folder writes them. */
const shown = (t: string): string =>
  withNoteMarks(t).replaceAll(PARAGRAPH_BREAK, " ¶ ").replaceAll("\u00a0", "⍽");

/**
 * The words that differ between two texts, one span per change: changed words that only spaces or punctuation part
 * are one change, as "Tobin Kowal" → "Elif Penry" is, and unchanged words part two. A join of a cell's
 * paragraphs (diff/cells.ts) is the kept paragraph's change, then the paragraph it took out, so no excerpt cuts words
 * across the paragraph mark, as "Form ¶ (    )⇥[Fill in…" → "Form" would.
 */
export function excerpts(before: string, after: string): Excerpt[] {
  const cut = before.lastIndexOf(PARAGRAPH_BREAK);
  if (cut >= 0 && !after.includes(PARAGRAPH_BREAK)) {
    const kept = before.slice(0, cut);
    return [
      ...(kept === after ? [] : excerpts(kept, after)),
      { was: shown(before.slice(cut + 1)), now: "" },
    ];
  }
  const { a, groups } = changesOf(before, after);
  const said =
    groups.length === 0 ? [{ was: before, now: after }] : groups.map((g) => widened(a, g));
  return said.map((e) => ({ was: shown(e.was), now: shown(e.now) }));
}

/** The words each change took out and put in, parted as `excerpts` parts them, with no word around them. */
export function replaced(before: string, after: string): Excerpt[] {
  const { a, groups } = changesOf(before, after);
  return groups.map((g) => ({ was: words(a.base, g.b0, g.b1), now: words(a.now, g.n0, g.n1) }));
}

/** Two texts aligned, and their changes: changed words that only spaces or punctuation part are one. */
function changesOf(before: string, after: string): { a: Alignment; groups: Bounds[] } {
  const a = align(
    unitsOf([{ t: "text", text: before, marks: [] }]),
    unitsOf([{ t: "text", text: after, marks: [] }]),
  );
  // A kept word whose characters differ, as a dash for another, is a change too (diff/lookalike.ts).
  const typed = a.pairs.flatMap(([b, n]) =>
    a.base.tokens[b]?.text === a.now.tokens[n]?.text ? [] : [{ b0: b, b1: b + 1, n0: n, n1: n + 1 }],
  );
  const groups: Bounds[] = [];
  for (const s of [...a.stretches, ...typed].sort((x, y) => x.b0 - y.b0 || x.n0 - y.n0)) {
    const last = groups.at(-1);
    if (last !== undefined && !a.base.tokens.slice(last.b1, s.b0).some((t) => LETTER.test(t.text)))
      [last.b1, last.n1] = [s.b1, s.n1];
    else groups.push({ b0: s.b0, b1: s.b1, n0: s.n0, n1: s.n1 });
  }
  return { a, groups };
}

/** Where each change stands in the two texts, by their characters: from and to in the old one, and in the new one. */
export function spansOf(
  before: string,
  after: string,
): { readonly was: readonly [number, number]; readonly now: readonly [number, number] }[] {
  const { a, groups } = changesOf(before, after);
  const at = (w: Alignment["base"], text: string, k: number): number => w.tokens[k]?.at ?? text.length;
  const end = (w: Alignment["base"], from: number, to: number): number => {
    const last = w.tokens[to - 1];
    return to <= from || last === undefined ? at(w, w === a.base ? before : after, from) : last.at + last.text.length;
  };
  return groups.map((g) => ({
    was: [at(a.base, before, g.b0), end(a.base, g.b0, g.b1)],
    now: [at(a.now, after, g.n0), end(a.now, g.n0, g.n1)],
  }));
}
