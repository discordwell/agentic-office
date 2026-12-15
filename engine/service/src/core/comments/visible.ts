// A thread whose range holds only deleted words is one Word does not draw, even with its reference mark inside the
// deletion. Word draws the thread and its reply once the range takes in kept words. So a reply to such a thread
// starts the thread's range at the kept words before it, where Word shows it; with none before it in the paragraph,
// it ends the range at the kept words after it.
// Word's own files, written with changes tracked: (a) a comment on words then all deleted has its range start before
// the w:del, its range end and reference inside it; Word draws no balloon, and Accept removes it. (b) A comment on a
// kept word and the words after it, the later ones then deleted, has its start before the kept word, its end and
// reference inside the w:del; Word draws it, and Accept removes it, kept word and all. (c) Words deleted, then
// commented: the range is around the w:del, the reference after it, outside; no balloon, and Accept removes it. A
// comment whose range takes in a kept word and whose reference is outside the deletion Word draws, and Accept keeps.
// A comment ao puts on struck words takes (b)'s form (struck.ts).
import { attr, type Named } from "../wml/index.ts";
import { decodeText } from "../xml/index.ts";

/**
 * Where a thread's range moves to show in Word: the kept run its start markers go before, or with no kept run before
 * it, the kept run its end markers go after (`ends`).
 */
export interface KeptStart {
  readonly run: number;
  /** The markers to move: the thread's starts, or with `ends`, its ends. */
  readonly starts: readonly number[];
  /** The kept run's words, which the result names. */
  readonly words: string;
  readonly ends?: true;
}

const inDeletion = (n: Named, i: number): boolean => {
  for (let p = n.t.parent[i] ?? -1; p >= 0; p = n.t.parent[p] ?? -1) {
    if (n.name[p] === "w:del") return true;
    if (n.name[p] === "w:p") return false;
  }
  return false;
};

const paragraphOf = (n: Named, i: number): number => {
  let p = n.t.parent[i] ?? -1;
  while (p >= 0 && n.name[p] !== "w:p") p = n.t.parent[p] ?? -1;
  return p;
};

/** The text of the w:t elements in run `run`. */
function runWords(n: Named, run: number): string {
  let out = "";
  for (let i = run + 1; i < (n.t.pair[run] ?? run); i++)
    if (n.name[i] === "w:t")
      out += decodeText(n.t.source.slice(n.t.start[i + 1] ?? 0, n.t.start[n.t.pair[i] ?? i] ?? 0));
  return out;
}

/** The first kept run of paragraph `p` between elements `from` and `to`, walking `step` (1 or -1); -1 for none. */
function keptRun(n: Named, from: number, to: number, step: 1 | -1): number {
  for (let i = from; i !== to; i += step) {
    if (n.name[i] !== "w:t" || inDeletion(n, i)) continue;
    const run = n.t.parent[i] ?? -1;
    if (n.name[run] === "w:r") return run;
  }
  return -1;
}

/**
 * The kept run before the range of the thread `ids` in story `n` when that range holds deleted words and no kept ones,
 * else the kept run after it; null when it holds kept words, holds no deleted ones, or its paragraph keeps none.
 */
export function keptStart(n: Named, ids: readonly string[]): KeptStart | null {
  const marks = (name: string): number[] => {
    const out: number[] = [];
    for (let i = 0; i < n.t.count; i++)
      if (n.name[i] === name && ids.includes(attr(n, i, "w", "id") ?? "")) out.push(i);
    return out;
  };
  const starts = marks("w:commentRangeStart");
  const end = Math.max(-1, ...marks("w:commentRangeEnd"));
  const first = Math.min(...starts);
  if (starts.length === 0 || end < first) return null;
  let deleted = false;
  for (let i = first + 1; i < end; i++) {
    if (n.name[i] === "w:t" && !inDeletion(n, i)) return null;
    if (n.name[i] === "w:delText") deleted = true;
  }
  if (!deleted) return null;
  const p = paragraphOf(n, first);
  const before = keptRun(n, first - 1, p, -1);
  if (before >= 0) return { run: before, starts, words: runWords(n, before) };
  const after = keptRun(n, end + 1, n.t.pair[p] ?? end, 1);
  if (after < 0) return null;
  return { run: after, starts: marks("w:commentRangeEnd"), words: runWords(n, after), ends: true };
}
