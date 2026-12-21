// The words a text change's receipt line shows: each changed stretch, with a word on each side when it is short, and
// a join of a cell's paragraphs as the kept paragraph's change and the paragraph it took out.
import { PARAGRAPH_BREAK } from "@agentic-office/contracts/marks";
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

/** One change's words, widened by a word on each side when either side is short. */
function widened(a: Alignment, g: Bounds): Excerpt {
  let { b0, b1, n0, n1 } = g;
  const short = (): boolean =>
    words(a.base, b0, b1).length < SHORT || words(a.now, n0, n1).length < SHORT;
  if (!short()) return { was: words(a.base, b0, b1), now: words(a.now, n0, n1) };
  while (b0 > 0 && n0 > 0 && !isWord(a.base.tokens[b0 - 1])) [b0, n0] = [b0 - 1, n0 - 1];
  if (b0 > 0 && n0 > 0) [b0, n0] = [b0 - 1, n0 - 1];
  while (b1 < a.base.tokens.length && n1 < a.now.tokens.length && !isWord(a.base.tokens[b1]))
    [b1, n1] = [b1 + 1, n1 + 1];
  if (b1 < a.base.tokens.length && n1 < a.now.tokens.length) [b1, n1] = [b1 + 1, n1 + 1];
  // The words on each side are context, so their punctuation is not shown: "within 30 days", not "within 30 days.".
  // A bracket whose pair the words hold stays: "[x]" was shown as "[x".
  const bare = (s: string): string =>
    s.replace(/^["'“‘]+|[.,;:!?"'”’]+$/gu, "").replace(/^[([](?!.*[)\]])|(?<![([].*)[)\]]$/gu, "");
  return { was: bare(words(a.base, b0, b1)), now: bare(words(a.now, n0, n1)) };
}

/** A paragraph break and a no-break space as the folder writes them. */
const shown = (t: string): string => t.replaceAll(PARAGRAPH_BREAK, " ¶ ").replaceAll("\u00a0", "⍽");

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
