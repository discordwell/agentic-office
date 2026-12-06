// A paragraph's own indent and tab stops as a save reads them off a line's words: these show on the line, so only a
// change from the base line's is one, each in place of the paragraph's own, and words taken off take its own off.
import { paraLookWord, type ParaLook } from "@agentic-office/contracts/marks";
import type { SetParagraph } from "@agentic-office/types";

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
