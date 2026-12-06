// The sentence for a ↳ line a save put back: the line as the document has it, and the line that writes its review
// or its thread in README.md's forms. A refusal and an applied save say it alike.

/** null: a ↳ line the agent wrote in no form a save writes. */
export function restoredText(was: string | null): string {
  if (was === null)
    return "a save does not write this ↳ line, so it is not saved. README.md shows the forms it writes.";
  const kept = `a save puts back a ↳ line you remove or change, so the document keeps ${was}.`;
  const accept = was.replace(/^↳ (your )?pending /u, "↳ $1accept ");
  if (accept !== was)
    return `${kept} To accept the change, write ${accept}; to reject it, the same with "reject".`;
  const comment = /^↳ comment #(\S+) /u.exec(was)?.[1];
  if (comment !== undefined)
    return `${kept} To resolve it, write ${was.replace("↳ comment #", "↳ resolved #")}; to reply, add ↳ reply #${comment}: your reply.`;
  return kept;
}
