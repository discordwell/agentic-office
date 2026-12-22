// The line to write where a [ ] names no paragraph style the document has: the agent's own line with that mark put
// right, never the line the edit started from.
import type { RefusalReason } from "@agentic-office/contracts";
import { tagOf } from "../docx/diff/index.ts";
import { styleAtCommas } from "../docx/parse/lead.ts";

/** A [ ] at the start of a line's words, or of a paragraph's in a row's cell: what stands before it, and its words. */
const TAG = /(^(?:\{[0-9a-z]{6}\} )?(?:\| )?|(?<= )\| | ¶ (?:\{[0-9a-z]{6}\} )?)\[([^\]]*)\]/gu;

/** The words in [ ] that a line of the document has as text, "\[day]". */
const literals = (line: string): ReadonlySet<string> =>
  new Set([...line.matchAll(/\\\[([^\]]*)\]/gu)].map((m) => m[1] ?? ""));

/**
 * `wrote` with each [ ] that names the style refused put right: [ written as text, \[, so its words stay, or the name
 * taken out where the rest of the [ ] is look words, or its words parted by " · " where commas part a style and look
 * words. A [ ] whose words `was`, the document's line, has as text is text
 * again with it, so one paste fixes the line. Null where no [ ] of the line names the style.
 */
export function styleAsText(
  wrote: string | null,
  was: string | null,
  reason: RefusalReason,
): string | null {
  if (wrote === null || reason.code !== "style_not_found" || reason.type !== "paragraph")
    return null;
  const own = literals(was ?? "");
  let found = false;
  const line = wrote.replace(TAG, (all: string, lead: string, words: string) => {
    const parts = words.split(" · ");
    const names = parts.includes(reason.style);
    found ||= names;
    if (!names && !own.has(words)) return all;
    const parted = names && !own.has(words) ? styleAtCommas(reason.style) : null;
    if (parted !== null)
      return `${lead}[${parts.flatMap((x) => (x === reason.style ? parted : [x])).join(" · ")}]`;
    const looks = parts.filter((x) => x !== reason.style);
    // A cell's [ ] has one style's name at most; a body line's words after it can be another.
    const looked = looks.length > 0 && (/[|¶]/u.test(lead) || tagOf(looks) === null);
    return looked && !own.has(words) ? `${lead}[${looks.join(" · ")}]` : `${lead}\\[${words}]`;
  });
  return found ? line : null;
}
