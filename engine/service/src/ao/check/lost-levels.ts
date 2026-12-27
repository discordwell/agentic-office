// Points of a list that stood a level under another one and stand beside it now, in a slide's text or a Word file's: a
// script that writes a list's lines anew gives each the first level. By the words that stand, where the point above them
// stands too; and one written anew in its place, where others of the list still stand under theirs.
import { cut, some, type Finding } from "./things.ts";

export interface Line {
  readonly words: string;
  /** Where its words begin, in EMU. */
  readonly left: number;
}

export interface LostLevel {
  readonly words: string;
  /** Its place among the lines before, and now. */
  readonly was: number;
  readonly now: number;
  /** Whether other words stood there. */
  readonly anew: boolean;
}

/** Lines that begin less than this apart, in EMU, stand under each other: a twentieth of an inch. */
const BESIDE = 45_720;
/** So many others of a list that kept their level show that a line written anew was to have its own. */
const OTHERS = 2;

const isDeeper = (a: Line, b: Line): boolean => a.left - b.left > BESIDE;
/** The place of the one line of these words; -1 for none, or for several. */
function placeOf(lines: readonly Line[], words: string): number {
  const at = lines.findIndex((l) => l.words === words);
  return lines.findLastIndex((l) => l.words === words) === at ? at : -1;
}

/** Those of one list, by its lines as they were and as they are. */
export function lostLevelsIn(was: readonly Line[], now: readonly Line[]): LostLevel[] {
  /** The place of the line that each one stands under; -1 for none. */
  const above = was.map((l, k) => was.findLastIndex((o, i) => i < k && isDeeper(l, o)));
  const isUnder = (lines: readonly Line[], k: number, up: number): boolean => {
    const [l, o] = [lines[k], lines[up]];
    return l !== undefined && o !== undefined && isDeeper(l, o);
  };
  const same = was.length === now.length;
  const kept = same ? above.filter((up, k) => up >= 0 && isUnder(now, k, up)).length : 0;
  return was.flatMap((a, k): LostLevel[] => {
    const [up, over] = [above[k] ?? -1, was[above[k] ?? -1]];
    if (over === undefined) return [];
    const [at, overAt] = [placeOf(now, a.words), placeOf(now, over.words)];
    const beside = (b: Line | undefined): b is Line => b !== undefined && isDeeper(a, b);
    if (at >= 0) return overAt >= 0 && overAt < at && beside(now[at]) && !isUnder(now, at, overAt) ? [{ words: a.words, was: k, now: at, anew: false }] : [];
    const b = now[k];
    return kept >= OTHERS && beside(b) && !isUnder(now, k, up) && placeOf(was, b.words) < 0 ? [{ words: b.words, was: k, now: k, anew: true }] : [];
  });
}

/** What is typed before a line's words: a gap, and a mark, "  - Oil the winch". */
const TYPED = /^(\s*)(?:([-–—*•▪◦·])\s+)?/u;
/** A gap this much wider than another is a level more: two blanks, where a tab counts for four. */
const GAP = 2;
/** A second kind of mark on so many lines, some of which stand between those with the first, is a level of its own. */
const KIND = 2;

/** A line's words, less what is typed before them. */
export const lessTyped = (line: string): string => line.replace(TYPED, "");

/** How many levels down each line of a list stands by what is typed before it: by the gap before its mark, else by its kind of mark, as "*" among lines with "-". */
export function typedLevels(lines: readonly string[]): number[] {
  const marked = lines.map((l) => {
    const [, gap = "", mark] = TYPED.exec(l) ?? [];
    return mark === undefined ? null : { gap: gap.replaceAll("\t", "    ").length, mark: /[-–—]/u.test(mark) ? "-" : mark };
  });
  const byGap: number[] = [];
  for (const [k, m] of marked.entries()) {
    const up = m === null ? -1 : marked.findLastIndex((o, i) => i < k && o !== null && m.gap - o.gap >= GAP);
    byGap.push(up < 0 ? 0 : (byGap[up] ?? 0) + 1);
  }
  if (byGap.some((n) => n > 0)) return byGap;
  const each = marked.filter((m) => m !== null);
  const [first, second, ...more] = [...new Set(each.map((m) => m.mark))];
  const [ones, others] = [first, second].map((mark) => marked.flatMap((m, k) => (m?.mark === mark ? [k] : []))) as [number[], number[]];
  const isLevel = second !== undefined && more.length === 0 && each.length === lines.length && Math.min(ones.length, others.length) >= KIND && (ones.at(-1) ?? 0) > (others[0] ?? 0);
  return marked.map((m) => (isLevel && m?.mark === second ? 1 : 0));
}

/** What is said of those of one list. `by`: how a script puts them back. `typed`: whether marks typed before them alone showed their level. */
export function levelsSaid(lost: readonly LostLevel[], home: string, at: string, by: string, typed = false): Finding[] {
  const [first] = lost;
  if (first === undefined) return [];
  const [one, quoted] = [lost.length === 1, some(lost.map((l) => `"${cut(l.words, 40)}"`))];
  return [
    {
      key: `levels lost ${home} ${lost.map((l) => l.words.slice(0, 40)).join("|")}`,
      at,
      seen: one
        ? first.anew
          ? `${quoted} took the place of a point a level under the one above it and stands beside that now`
          : `${quoted} stood a level under the point above it${typed ? ", by the mark typed before it," : ""} and stands beside it now`
        : `${lost.length} points stood a level under the one above them${typed ? ", by the marks typed before them," : ""} and stand beside it now: ${quoted}`,
      fix: `Put ${one ? "it" : "them"} under it again (${by}), or say in your reply that ${one ? "it is a point of its own" : "they are points of their own"}`,
      rank: 2,
    },
  ];
}
