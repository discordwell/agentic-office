// The sentence for a ↳ line a save put back: the line as the document has it, and the line that writes its review
// or its thread in README.md's forms. A refusal and an applied save say it alike.

/** A ↳ line's words, its decision word ("comment", "resolved", "accept" and the like) read as one. */
const wordsOf = (line: string): string[] =>
  line.replace(/^↳ (your )?[a-z]+ /u, "↳ $1_ ").split(" ");

/**
 * The words the agent's line changed in the document's, besides its decision word: `"traveling" where the document
 * has "travelling"`; null where only that word changed. Long runs are cut to their first words.
 */
function changedWords(was: string, wrote: string): string | null {
  const [a, b] = [wordsOf(was), wordsOf(wrote)];
  let head = 0;
  while (head < a.length && head < b.length && a[head] === b[head]) head++;
  let tail = 0;
  while (tail < a.length - head && tail < b.length - head && a.at(-1 - tail) === b.at(-1 - tail)) tail++;
  // A run's quote marks and colon are the line's own, not words.
  const span = (w: readonly string[]): string => {
    const run = w.slice(head, w.length - tail);
    const text = run.slice(0, 6).join(" ").replace(/^"+|[":]+$/gu, "");
    return `"${text}${run.length > 6 ? " …" : ""}"`;
  };
  if (head === a.length && head === b.length) return null;
  // A line of another shape is no rewording of this one: what differs is all of it, and says nothing.
  if ((head + tail) * 2 < Math.min(a.length, b.length)) return null;
  const mine = b.length - tail > head ? span(b) : "nothing";
  const theirs = a.length - tail > head ? span(a) : "nothing";
  return `your line has ${mine} where the document has ${theirs}`;
}

/** A ↳ line typed as a pending change's, and what to write in its place. */
const TYPED_CHANGE = /^↳ (?:your )?(?:pending|accept|reject) (?!#)/u;
const MAKES_NONE =
  'a "pending" ↳ line lists a tracked change and makes none: to make the change, edit the words of the line it is about in a tracked save.';

/**
 * `was`: the document's line, null for a ↳ line the agent wrote in no form a save writes. `wrote`: the agent's line,
 * where it changed one. `now`: the document's line as the folder shows it after the save, where that is known.
 */
export function restoredText(was: string | null, wrote?: string, now: string | null = was): string {
  const typed = wrote !== undefined && TYPED_CHANGE.test(wrote);
  if (was === null && typed) return `this ↳ line is not saved, as ${MAKES_NONE}`;
  if (was === null || now === null)
    return "a save does not write this ↳ line, so it is not saved. README.md shows the forms it writes.";
  const changed = wrote === undefined ? null : changedWords(was, wrote);
  const said = `a save puts back a ↳ line you remove or change, so the document keeps ${now}${changed === null ? "" : `: ${changed}, and only its decision word may change`}`;
  const kept = /[.!?]$/u.test(said) ? said : `${said}.`;
  const accept = now.replace(/^↳ (your )?pending /u, "↳ $1accept ");
  if (accept !== now)
    return `${kept} To accept the change, write ${accept}; to reject it, the same with "reject".`;
  const comment = /^↳ comment #(\S+) /u.exec(now)?.[1];
  if (comment !== undefined && typed) return `${kept} A${MAKES_NONE.slice(1)}`;
  if (comment !== undefined)
    return `${kept} To resolve it, write ${now.replace("↳ comment #", "↳ resolved #")}; to reply, add ↳ reply #${comment}: your reply.`;
  return kept;
}
