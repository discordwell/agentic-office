// The agent's lines of styles.md that stand for one line of the file's. A style's line edited in place stands for
// itself; a second line typed for the style under the same marker, as a save that wrote the style's first paragraph
// but not its look leaves one, is that line's edit where the line itself was left as it was.
import { languagesOf } from "./style-change.ts";
import type { Row } from "./styles.ts";

export const sameLine = (a: Row, b: Row): boolean => a.key === b.key && a.style === b.style;

/** A row's look, its count aside. */
export const lookKey = (r: Row): string =>
  JSON.stringify([r.spacing, r.face, r.ink, languagesOf(r, r)]);

/**
 * The agent's lines for the file's line `row`: the one that gives it another look, or its own where none does; two or
 * more that each give it another; none where the agent took it out.
 */
export function linesFor(row: Row, now: readonly Row[]): readonly Row[] {
  const mine = now.filter((r) => sameLine(r, row));
  const whole = (r: Row): string => `${lookKey(r)}\u0000${r.rest}`;
  const looks = new Map(
    mine.filter((r) => whole(r) !== whole(row)).map((r) => [whole(r), r] as const),
  );
  return looks.size === 0 ? mine.slice(0, 1) : [...looks.values()];
}

export const TWO_LOOKS = (style: string): string =>
  `styles.md gives the style ${style} two looks, each on a line of its own: keep the line with the look you mean, and delete the other.`;
