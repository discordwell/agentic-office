// Two fields of one form that give one thing: the child's name on the first page and the last, the first day and the
// day the fee starts. A field is its label's own fact, so one is taken for another only where both labels say the same.
import type { Value } from "./changed.ts";
import { datesIn } from "./dates.ts";
import { stem, tells } from "./figures.ts";
import { wordsOf } from "./names.ts";
import type { Place } from "./places.ts";

const STARTS =
  /(?<!\p{L})(?:first|starts?|starting|begins?|beginning|commenc\p{L}+|from|ab|beginn|début|commence|inicio|empieza|início|começa|inizio|eerste|begin|första|börjar|første|starter|od|początek)(?!\p{L})/iu;
const stems = (label: string): Set<string> => new Set((label.match(/\p{L}{3,}/gu) ?? []).filter(tells).map(stem));
const within = (a: ReadonlySet<string>, b: ReadonlySet<string>): boolean => a.size > 0 && [...a].every((w) => b.has(w));

/** Whether a place is a form's field, and no cell of a sheet. */
export const isField = (p: Place): boolean => p.label !== undefined && p.table === undefined;

/** Whether the field left gives what the changed one gave: `was`, whole. */
export function oneFact(k: Value["k"], was: string, changed: Place, left: Place): boolean {
  const [a, b] = [changed.label ?? "", left.label ?? ""];
  if (k === "date") return (STARTS.test(a) && STARTS.test(b)) || datesIn(left.text).length > 1;
  return k === "name" && wordsOf(was).length > 1 && (within(stems(a), stems(b)) || within(stems(b), stems(a)));
}
