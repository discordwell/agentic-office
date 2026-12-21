// A paragraph's own indent and tab stops as a save reads them off a line's words: these show on the line, so only a
// change from the base line's is one, each in place of the paragraph's own, and words taken off take its own off. A
// cell paragraph's [ ] shows its own alignment, space before and after and line spacing too, which a body line's look
// words carry (looks.ts).
import { paraLookWord, type ParaLook } from "@agentic-office/contracts/marks";
import type { SetParagraph } from "@agentic-office/types";
import { spacingWord, type Spacing, type Written } from "./styles.ts";

function paraLookOf(words: readonly string[]): ParaLook {
  const out: ParaLook = {};
  for (const w of words) paraLookWord(w, out);
  return out;
}

/** What `now`'s indent and tab words change from `base`'s, as set_paragraph fields. */
export function ownLookFields(
  base: readonly string[],
  now: readonly string[],
): Pick<SetParagraph, "indent" | "tabs"> {
  const was = paraLookOf(base);
  const is = paraLookOf(now);
  return {
    ...(JSON.stringify(was.indent ?? null) === JSON.stringify(is.indent ?? null)
      ? {}
      : { indent: is.indent ?? null }),
    ...(JSON.stringify(was.tabs ?? []) === JSON.stringify(is.tabs ?? [])
      ? {}
      : { tabs: is.tabs ?? null }),
  };
}

/** The looks of a paragraph a cell's [ ] takes as styles.md words them, each by its field of set_paragraph. */
const CELL_LOOKS = {
  align: "align",
  before: "spaceBefore",
  after: "spaceAfter",
  line: "lineSpacing",
} as const;
type CellField = (typeof CELL_LOOKS)[keyof typeof CELL_LOOKS];
const KEYS = Object.keys(CELL_LOOKS) as readonly (keyof typeof CELL_LOOKS)[];

function writtenIn(words: readonly string[]): Written {
  const out: Written = {};
  for (const w of words) spacingWord(w, out);
  return out;
}

/** A word of its paragraph's space a cell's [ ] takes: "6 pt before", "6 pt after", "line 1.15". */
export function isSpaceWord(word: string): boolean {
  const w = writtenIn([word]);
  return w.before !== undefined || w.after !== undefined || w.line !== undefined;
}

/** What a word taken off a cell paragraph leaves: its style's look, left and with no space where that sets none. */
export type LookOff = Pick<Spacing, keyof typeof CELL_LOOKS>;
export const NO_LOOK: LookOff = { align: "left", before: 0, after: 0, line: 1 };

/**
 * What a cell paragraph's `now` words change from `base`'s: its indent and tabs, and its alignment, its space and its
 * lines, which, taken off, become `off`, its style's, since the [ ] shows only a look its style does not give; null for
 * a field `moved` says the save changes in that style, so its own goes.
 */
export function cellLookFields(
  base: readonly string[],
  now: readonly string[],
  off: LookOff,
  moved: (field: CellField) => boolean = () => false,
): Pick<SetParagraph, "indent" | "tabs" | CellField> {
  const [was, is] = [writtenIn(base), writtenIn(now)];
  const changed = KEYS.filter((k) => was[k] !== is[k]);
  return {
    ...ownLookFields(base, now),
    ...Object.fromEntries(
      changed.map((k) => [CELL_LOOKS[k], is[k] ?? (moved(CELL_LOOKS[k]) ? null : off[k])]),
    ),
  };
}
