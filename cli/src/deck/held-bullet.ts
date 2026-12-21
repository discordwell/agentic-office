// A line whose bullet a save set, against what the file read back after it draws before the line: a bullet, none, or a
// number written as its list's are.
import type { Change } from "./change.ts";
import { bulletGiven, bulletTaken, numberGiven } from "./diff-paras.ts";

/** Whether two numbers are written alike: figures or letters, and the sign after them. */
const alike = (a: string, b: string): boolean =>
  /^\d/u.test(a) === /^\d/u.test(b) && a.replace(/^(?:\d+|[a-z]+)/u, "") === b.slice(-1);

/**
 * Whether the file draws what the change set, with what stands there instead; null for a change of no line's bullet.
 * `drawn`: the bullet or number the file draws before each line that has one, by the line's anchor.
 */
export function bulletHeld(
  c: Change,
  drawn: ReadonlyMap<string, string>,
): { readonly holds: boolean; readonly now: string } | null {
  const given = bulletGiven(c);
  if (given !== null) return { holds: drawn.has(given), now: "no bullet" };
  const taken = bulletTaken(c);
  if (taken !== null) return { holds: !drawn.has(taken), now: "its bullet" };
  const number = numberGiven(c);
  if (number === null) return null;
  const now = drawn.get(number.anchor);
  return { holds: now !== undefined && alike(now, number.first), now: now ?? "no number" };
}
