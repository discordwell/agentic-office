// A cause that stands in many places, said once with all of them, and not of a file that had it before: that is its way,
// in whatever words, and an edit of such a line made nothing worse.
import type { Finding } from "@agentic-office/service/ao/check";
import type { Look } from "./parts.ts";

/** A place a cause stands in: `key` the same while its words do, `slide` its slide's number. */
export interface Spot {
  readonly key: string;
  readonly slide: number;
}

/** What `find` finds in the file as it is, in one finding; nothing where it finds any in the file as it was. */
export function saidOnce<R, P extends Spot>({ was, now }: Look<R>, find: (read: R) => readonly P[], say: (spots: readonly P[], first: P) => Omit<Finding, "key" | "at">): Finding[] {
  if (was !== null && find(was).length > 0) return [];
  const spots = find(now);
  const [first] = spots;
  return first === undefined ? [] : [{ key: first.key, at: slidesOf(spots), ...say(spots, first) }];
}

/** "slide 4", "slides 2, 4-7 and 9". */
export function slidesOf(spots: readonly Spot[]): string {
  const numbers = [...new Set(spots.map((s) => s.slide))].toSorted((a, b) => a - b);
  const runs: [number, number][] = [];
  for (const n of numbers) {
    const last = runs.at(-1);
    if (last !== undefined && n === last[1] + 1) last[1] = n;
    else runs.push([n, n]);
  }
  const parts = runs.flatMap(([a, b]) => (b === a ? [`${a}`] : b === a + 1 ? [`${a}`, `${b}`] : [`${a}-${b}`]));
  return numbers.length === 1 ? `slide ${parts.join("")}` : `slides ${parts.slice(0, -1).join(", ")}${parts.length > 1 ? " and " : ""}${parts.at(-1) ?? ""}`;
}

/** Words quoted in a finding, the first of them where they are many. */
export const quoted = (words: string, most = 40): string => `"${words.length <= most ? words : `${words.slice(0, words.lastIndexOf(" ", most) > most / 2 ? words.lastIndexOf(" ", most) : most).trimEnd()}…`}"`;
