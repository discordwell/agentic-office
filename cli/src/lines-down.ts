// How many lines a drawn page holds one under another: words side by side, as a table's cells or a page's columns stand,
// are one line to a reader.
import type { PageText } from "./page-lines.ts";

/** Feet this near, as a share of the page's height, are at one height. */
const LEVEL = 0.002;
/**
 * A line's box, its letters' own, laps the foot of the line it stands under by at most this share of its height, a
 * capital's accent at most; a word set midway down a taller cell laps the lines beside it by more.
 */
const LAP = 1 / 8;

/** The foot of each line that stands under the one before it, of the page's lines that `keep` says. */
export function feetDown(page: PageText, keep: readonly boolean[]): number[] {
  const { tops, feet = [] } = page;
  const kept = feet
    .flatMap((foot, k) => (keep[k] === true ? [{ top: tops?.[k] ?? foot, foot }] : []))
    .sort((a, b) => a.foot - b.foot);
  const out: number[] = [];
  for (const { top, foot } of kept) {
    const over = out.at(-1);
    if (over !== undefined && (foot - over <= LEVEL || over - top > LAP * (foot - top))) continue;
    out.push(foot);
  }
  return out;
}

/** How many lines `keep` says stand one under another; every one of them where the drawing gives no places. */
export const linesDown = (page: PageText, keep: readonly boolean[]): number =>
  page.feet === undefined ? keep.filter(Boolean).length : feetDown(page, keep).length;
