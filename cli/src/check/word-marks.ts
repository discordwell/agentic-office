// The lines of a Word list that have two marks, the list's own and one typed before the words, as a script leaves them
// that puts "1. Scope" in a numbered style. A file whose lists had them so before keeps its way.
import { cut, twiceMarked, type Finding } from "@agentic-office/service/ao/check";
import type { WordLook } from "./parts.ts";

const NAMED = 3;

export function markFindings(at: WordLook): Finding[] {
  const was = at.was === null ? null : twiceMarked(at.was);
  if (was !== null && was.twice.length > 0 && was.twice.length * 2 >= was.lines) return [];
  const had = new Set(was?.twice.map((l) => l.words));
  const lines = twiceMarked(at.now).twice.filter((l) => !had.has(l.words));
  const [first] = lines;
  if (first === undefined) return [];
  const one = lines.length === 1;
  const more = lines.length - NAMED;
  const named = `${lines.slice(0, NAMED).map((l) => `"${cut(`${l.own} ${l.words}`, 36)}"`).join(", ")}${more > 0 ? ` and ${more} more` : ""}`;
  const counts = lines.every((l) => /[\p{L}\p{N}]/u.test(l.own));
  return [
    {
      key: `marks twice ${first.words}`,
      at: "the text",
      seen: `${one ? "a list line has two marks" : `${lines.length} list lines have two marks each`}, the list's own and a typed one: ${named}`,
      fix: counts ? `Take the typed ${one ? "one" : "ones"} out: the list draws its own` : `Take one of the two away from ${one ? "it" : "each"}, the typed one or the list's`,
      rank: 2,
    },
  ];
}
