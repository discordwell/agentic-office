// The word diff inside a paired block, through the one word diff (ops/diff.ts), and the rewrite rule: Word edits a
// pair in place only while its diff keeps about an eighth of the longer block's text.
import { isCounted, tokenize, wordRegions, type Region } from "../ops/diff.ts";

/** Below this share of the longer block's characters kept, a compared pair is rewritten, not edited. */
export const REWRITE_KEEPS: number = 1 / 8;

export interface WordDiff {
  /** Regions of the before text, as the writer takes them. Exact: a quote that differs differs. */
  readonly regions: readonly Region[];
  readonly deleted: readonly string[];
  readonly inserted: readonly string[];
  readonly wordsDeleted: number;
  readonly wordsInserted: number;
  /** The share of the longer block's characters, spaces aside, that the diff keeps. */
  readonly keeps: number;
  readonly rewritten: boolean;
  /** Tokens before times tokens after: the size of the diff's table. */
  readonly tokenPairs: number;
}

const SPACE = /\s/u;

export function wordCount(text: string): number {
  return tokenize(text).filter((t) => isCounted(t.text)).length;
}

function visible(text: string): number {
  let n = 0;
  for (const ch of text) if (!SPACE.test(ch)) n++;
  return n;
}

/** The regions as a reader names them: regions with only spaces kept between them read as one change. */
function spans(before: string, regions: readonly Region[]): { gone: string; added: string }[] {
  const out: { from: number; to: number; gone: string; added: string }[] = [];
  for (const r of regions) {
    const last = out.at(-1);
    const between = last === undefined ? "" : before.slice(last.to, r.from);
    if (last !== undefined && between.trim() === "") {
      last.gone = before.slice(last.from, r.to);
      last.added = `${last.added}${between}${r.text}`;
      last.to = r.to;
    } else out.push({ from: r.from, to: r.to, gone: before.slice(r.from, r.to), added: r.text });
  }
  return out;
}

export function diffWords(before: string, after: string): WordDiff {
  const regions = wordRegions(before, 0, after, true);
  const removed = regions.reduce((n, r) => n + visible(before.slice(r.from, r.to)), 0);
  const deleted: string[] = [];
  const inserted: string[] = [];
  for (const sp of spans(before, regions)) {
    if (sp.gone.trim() !== "") deleted.push(sp.gone.trim());
    if (sp.added.trim() !== "") inserted.push(sp.added.trim());
  }
  const longer = Math.max(visible(before), visible(after));
  const keeps = longer === 0 ? 1 : (visible(before) - removed) / longer;
  return {
    regions,
    deleted,
    inserted,
    wordsDeleted: deleted.reduce((n, d) => n + wordCount(d), 0),
    wordsInserted: inserted.reduce((n, d) => n + wordCount(d), 0),
    keeps,
    rewritten: keeps < REWRITE_KEEPS,
    tokenPairs: tokenize(before).length * tokenize(after).length,
  };
}
