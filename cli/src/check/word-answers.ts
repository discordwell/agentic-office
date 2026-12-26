// The controls of a filled Word form that still print their own prompt, "Click or tap here to enter text.", where the
// others got their answers. A form nobody has begun on, a new form, and a line for a signer to fill in are as they
// should be.
import { answersIn, cut, type Answer, type Finding } from "@agentic-office/service/ao/check";
import type { WordLook } from "./parts.ts";

const NAMED = 3;
/** Answers given in the change from which a prompt left is an oversight, and in a file with no old one to go by. */
const FILLED = 2;
const FILLED_ALONE = 4;

/** What another person fills in later, or nobody has to. */
const LATER =
  /sign|unterschr|underskr|underteckn|firma|handtek|assin|allekirj|podpis|подпис|witness|office use|approv|optional|if any|if applicable|if different|valgfri|freiwillig|facultati|opcional/iu;
const later = (a: Answer): boolean => LATER.test(`${a.asked} ${a.shows}`);

/** Those still open, and how many were answered: since the old file, or, with none known, in all. */
function sinceOld(was: readonly Answer[] | null, now: readonly Answer[]): { left: readonly Answer[]; filled: number } | null {
  const open = now.filter((a) => a.open);
  if (was === null) {
    const filled = now.length - open.length;
    return filled >= FILLED_ALONE && filled >= FILLED_ALONE * open.length ? { left: open, filled } : null;
  }
  const asked = new Map(was.filter((a) => a.open).map((a) => [a.key, a.shows] as const));
  // An answer that the control still takes for its prompt is given all the same (word-controls-off.ts names it).
  const isLeft = (a: Answer): boolean => a.open && asked.get(a.key) === a.shows;
  const left = open.filter(isLeft);
  const filled = now.filter((a) => asked.has(a.key) && !isLeft(a)).length;
  return filled >= FILLED && filled >= left.length ? { left, filled } : null;
}

export function answerFindings(at: WordLook): Finding[] {
  const since = sinceOld(at.was === null ? null : answersIn(at.was), answersIn(at.now));
  if (since === null) return [];
  return [...Map.groupBy(since.left.filter((a) => !later(a)), (a) => a.shows)].map(([prompt, left]) => {
    const one = left.length === 1;
    const asked = [...new Set(left.map((a) => a.asked).filter((w) => w !== ""))];
    const more = asked.length - NAMED;
    const beside = asked.length === 0 ? "" : ` (${asked.slice(0, NAMED).map((w) => `"${cut(w, 32)}"`).join(", ")}${more > 0 ? ` and ${more} more` : ""})`;
    return {
      key: `answers prompt ${prompt}`,
      at: "the form",
      seen: `${one ? "a field still prints" : `${left.length} fields still print`} the form's own prompt "${cut(prompt, 48)}"${beside}, where ${since.filled} others ${at.was === null ? "hold other words" : "were filled in"}`,
      fix: `Fill ${one ? "it" : "them"} in, or name in your reply what is still open`,
      rank: 2 as const,
    };
  });
}
