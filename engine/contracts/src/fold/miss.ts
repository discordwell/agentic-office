// The closest miss (expected_text_mismatch.closest): where `expect` almost matches a block, the text there and the
// one character that differs, so the model can correct its call without another read.
import { foldMap, sourceSpanOf, type FoldMap } from "./fold.ts";

export interface ClosestMiss {
  readonly text: string;
  readonly differs: string;
}

/** A miss is reported only when at least this many folded characters, or all but one, matched. */
const MIN_MATCH = 3;

function codePoint(c: string): string {
  return `U+${(c.codePointAt(0) ?? 0).toString(16).toUpperCase().padStart(4, "0")}`;
}

function sourceChar(text: string, map: FoldMap, folded: number): string {
  const at = map.source[folded];
  return at === undefined ? "" : String.fromCodePoint(text.codePointAt(at) ?? 0);
}

/** The longest n such that `needle(n)` occurs in `hay`, with where it occurs. The property is monotone in n. */
function longest(
  hay: string,
  max: number,
  needle: (n: number) => string,
): { n: number; at: number } {
  let lo = 0;
  let hi = max;
  while (lo < hi) {
    const mid = (lo + hi + 1) >> 1;
    if (hay.includes(needle(mid))) lo = mid;
    else hi = mid - 1;
  }
  return { n: lo, at: hay.indexOf(needle(lo)) };
}

function describe(docChar: string, givenChar: string): string {
  if (docChar === "")
    return `the block ends where expect has "${givenChar}" (${codePoint(givenChar)})`;
  return `the document has "${docChar}" (${codePoint(docChar)}) where expect has "${givenChar}" (${codePoint(givenChar)})`;
}

/**
 * The block text nearest to `expect`: the longest folded prefix, or suffix, of expect that the folded block holds,
 * read to expect's length, and the first character where the two part. Null when expect matches, or nothing does.
 */
export function closestMiss(blockText: string, expect: string): ClosestMiss | null {
  const b = foldMap(blockText);
  const e = foldMap(expect);
  const want = e.folded;
  if (want === "" || b.folded.includes(want)) return null;
  const pre = longest(b.folded, want.length, (n) => want.slice(0, n));
  const suf = longest(b.folded, want.length, (n) => want.slice(want.length - n));
  const best = Math.max(pre.n, suf.n);
  if (best < Math.min(MIN_MATCH, want.length - 1) || best === 0) return null;
  if (pre.n >= suf.n) {
    const span = sourceSpanOf(
      b,
      blockText,
      pre.at,
      Math.min(pre.at + want.length, b.folded.length),
    );
    return {
      text: blockText.slice(span.from, span.to),
      differs: describe(sourceChar(blockText, b, pre.at + pre.n), sourceChar(expect, e, pre.n)),
    };
  }
  const start = Math.max(0, suf.at - (want.length - suf.n));
  const span = sourceSpanOf(b, blockText, start, suf.at + suf.n);
  const k = want.length - suf.n - 1;
  const docChar = suf.at === 0 ? "" : sourceChar(blockText, b, suf.at - 1);
  return {
    text: blockText.slice(span.from, span.to),
    differs:
      docChar === ""
        ? `the block starts where expect has "${sourceChar(expect, e, k)}" (${codePoint(sourceChar(expect, e, k))})`
        : describe(docChar, sourceChar(expect, e, k)),
  };
}
