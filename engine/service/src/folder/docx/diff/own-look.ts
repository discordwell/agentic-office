// A paragraph's own indent and tab stops as a save reads them off a line's words: these show on the line, so only a
// change from the base line's is one, each in place of the paragraph's own, and words taken off take its own off. A
// cell paragraph's [ ] shows its own alignment too, which a body line's look words carry (looks.ts).
import { paraLookWord, type ParaLook } from "@agentic-office/contracts/marks";
import type { SetParagraph } from "@agentic-office/types";
import { ALIGNS } from "./styles.ts";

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

type Align = NonNullable<SetParagraph["align"]>;
const alignIn = (words: readonly string[]): Align | undefined =>
  words.flatMap((w) => (Object.hasOwn(ALIGNS, w) ? [ALIGNS[w]] : [])).find((a) => a !== undefined);

/**
 * What a cell paragraph's `now` words change from `base`'s: its indent and tabs, and its alignment, which, taken off,
 * becomes `off`, its style's, since the [ ] shows only an alignment its style does not give; null where the save
 * changes that style or its alignment, so its own goes.
 */
export function cellLookFields(
  base: readonly string[],
  now: readonly string[],
  off: Align | null,
): Pick<SetParagraph, "indent" | "tabs" | "align"> {
  const was = alignIn(base);
  const is = alignIn(now);
  return { ...ownLookFields(base, now), ...(was === is ? {} : { align: is ?? off }) };
}
