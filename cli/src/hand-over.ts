// The faults a session's saves left in a file, said once before its work is called done: before a turn ends (ao pending,
// which the plugin's Stop hook asks) and before ao close closes. A receipt names a fault in the middle of a long answer
// two saves ago; here it stands alone, with its place, what a person sees and what to write.
import { plural } from "@agentic-office/contracts/view";
import type { Paths } from "@agentic-office/host/state";
import { sessionId } from "./sessions.ts";
import { faultsDue, type StillFault } from "./still-faults.ts";
import type { Said } from "./verbs.ts";

/** The faults said one by one; past this many the rest are counted. */
const SHOWN = 5;

const NAMED = ["A receipt named it.", "A receipt named both.", "Receipts named them all."] as const;

/** Which of the faults a receipt named before. */
function namedText(faults: readonly StillFault[]): string[] {
  const n = faults.filter((f) => f.named).length;
  if (n === 0) return [];
  return n === faults.length ? [NAMED[Math.min(n, 3) - 1] ?? ""] : [`Receipts named ${n} of them.`];
}

/**
 * The faults due of one file, as lines; none where none is. `first`: what stands before its name; `end`: how the work
 * goes on with a fault that stays, after "Mend them and save, or ".
 */
export function handedOver(
  p: Paths,
  name: string,
  session: string | null,
  say: { readonly first: string; readonly end: (one: boolean) => string },
): string[] {
  const due = faultsDue(p, session);
  if (due.length === 0) return [];
  const one = due.length === 1;
  const more = due.length - SHOWN;
  return [
    `${say.first}${name} still has ${plural(due.length, "fault")} that saves of this work left in it:`,
    ...due.slice(0, SHOWN).map((f) => `- ${f.at}: ${f.seen}. ${f.fix}.`),
    ...(more > 0 ? [`- and ${more} more`] : []),
    [...namedText(due), `Mend ${one ? "it" : "them"} and save, or ${say.end(one)}.`].join(" "),
  ];
}

/**
 * What a close answers in place of closing, the first time, where the file still has faults the command's session left
 * in it: they, and that a second close closes; null where there is nothing to say, and the close goes on.
 */
export function closeHeld(p: Paths, env: NodeJS.ProcessEnv): Said | null {
  const lines = handedOver(p, p.name, sessionId(env["CLAUDE_CODE_SESSION_ID"]), {
    first: "Not closed yet: ",
    end: (one) => `run ao close "${p.name}" again, which closes it as it is, and say in your reply why ${one ? "it" : "one"} stays`,
  });
  return lines.length === 0 ? null : { exit: 1, text: lines.join("\n") };
}
