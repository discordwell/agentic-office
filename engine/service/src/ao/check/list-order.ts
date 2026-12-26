// An entry that a change put into a list outside the list's order: the words of a contract defined from A to Z, and a
// new one under the last. Certain where every entry of before stands, and stood in the order of the alphabet.

/** Entries from which on their order is meant, and how many letters they begin with at least. */
const LEAST = 6;
const LETTERS = 4;
/** What a list keeps for its end, whatever its letter. */
const LAST = /^(?:others?|all other|misc\p{L}*|general|total|sum|various|sundr\p{L}*|un\p{L}+|not |n\/a|none|tb[acd]|sonstige\p{L}*|übrige\p{L}*|andere?|andre|annet|autres?|divers|otros?|altri)(?!\p{L})/iu;

const compare = new Intl.Collator(undefined, { sensitivity: "base", numeric: true, ignorePunctuation: true }).compare;
const inOrder = (all: readonly string[]): boolean => all.every((x, k) => k === 0 || compare(all[k - 1] ?? "", x) <= 0);

export interface OutOfOrder {
  readonly entry: string;
  /** Its index in the list as it is now. */
  readonly at: number;
  /** The entries it stands between now, and the one it belongs before; null at the list's ends. */
  readonly after: string | null;
  readonly before: string | null;
}

/** The entries of `now` that are not in `was` and stand out of its order; none where `was` had no order, or lost one. */
export function outOfOrder(was: readonly string[], now: readonly string[]): OutOfOrder[] {
  const old = new Set(was);
  if (was.length < LEAST || old.size < was.length || !was.every((x) => /^[^\p{L}\p{N}]*\p{L}/u.test(x)) || !inOrder(was) || new Set(was.map((x) => /\p{L}/u.exec(x)?.[0]?.toLowerCase())).size < LETTERS) return [];
  const kept = now.filter((x) => old.has(x));
  if (kept.length !== was.length || !inOrder(kept)) return [];
  return now.flatMap((entry, at): OutOfOrder[] => {
    if (old.has(entry) || LAST.test(entry)) return [];
    const above = now.slice(0, at).findLast((x) => old.has(x));
    const below = now.slice(at + 1).find((x) => old.has(x));
    if ((above === undefined || compare(above, entry) <= 0) && (below === undefined || compare(entry, below) <= 0)) return [];
    return [{ entry, at, after: above ?? null, before: kept.find((x) => compare(entry, x) < 0) ?? null }];
  });
}
