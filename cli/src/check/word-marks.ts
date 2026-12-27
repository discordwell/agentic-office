// The lines of a Word list that have two marks, the list's own and one typed before the words, as a script leaves them
// that puts "1. Scope" in a numbered style. A file whose lists had them so before keeps its way: half of all their lines,
// or some with the same two marks, as "☐ 3.1.2 A list of the roles" in a form that numbers what it asks for.
import { cut, twiceMarked, type Finding } from "@agentic-office/service/ao/check";
import type { WordLook } from "./parts.ts";

const NAMED = 3;
/** Old lines with the same two marks from which they are the file's way. */
const ITS_WAY = 3;

export function markFindings(at: WordLook): Finding[] {
  const was = at.was === null ? null : twiceMarked(at.was);
  if (was !== null && was.twice.length > 0 && was.twice.length * 2 >= was.lines) return [];
  const had = new Set(was?.twice.map((l) => l.words));
  const kinds = Map.groupBy(was?.twice ?? [], (l) => l.kind);
  const lines = twiceMarked(at.now).twice.filter((l) => !had.has(l.words) && (kinds.get(l.kind)?.length ?? 0) < ITS_WAY);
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
