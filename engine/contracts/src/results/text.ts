// What the result renderers share: lines that a tight budget may drop, in a fixed order, and the place phrase.
import type { Place } from "../projection.ts";

/**
 * A line of a result. tier 0 is never dropped. Under a tight budget the lines of tier 1 go first, then tier 2, and so
 * on: 1 proven-unchanged surfaces, 2 notes, 3 before text and long block text, 4 the text after.
 */
export interface Line {
  readonly text: string;
  readonly tier: number;
}
export const keep = (text: string): Line => ({ text, tier: 0 });
export const drop = (text: string, tier = 1): Line => ({ text, tier });

/** The text of the lines, after dropping droppable lines tier by tier, last first, until it fits the budget. */
export function fit(lines: readonly Line[], budgetChars: number): string {
  const kept = [...lines];
  const size = (): number => kept.reduce((n, l) => n + l.text.length + 1, -1);
  const tiers = [...new Set(lines.map((l) => l.tier).filter((t) => t > 0))].sort((a, b) => a - b);
  for (const tier of tiers) {
    for (let i = kept.length - 1; i >= 0 && size() > budgetChars; i--)
      if (kept[i]?.tier === tier) kept.splice(i, 1);
  }
  return kept.map((l) => l.text).join("\n");
}

/** "under "2. How to appeal", block 3", or "block 3" before the first heading. */
export function placeText(place: Place): string {
  return place.under === null ? `block ${place.nth}` : `under "${place.under}", block ${place.nth}`;
}

/** Where `needle` starts in `hay`, counted as doc.edit counts an occurrence. */
export function occurrences(hay: string, needle: string): number[] {
  if (needle === "") return [];
  const out: number[] = [];
  for (let at = hay.indexOf(needle); at !== -1; at = hay.indexOf(needle, at + 1)) out.push(at);
  return out;
}
