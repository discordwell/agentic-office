// A fault that a look at a finished file finds in it, whatever wrote it, as `ao check` says it; and which of those in a
// file its older version had not.

/** What was found, and where: a fault with the same sign is the same one, wherever its words or its cell stand by now. */
export interface Stands {
  readonly sign: string;
  readonly place: string;
}

export interface Fault extends Stands {
  /** Its place as a person names it: `sheet "Costs", C3`. */
  readonly at: string;
  /** What a person sees there, as the rest of a sentence that starts with the place. */
  readonly seen: string;
  /** What puts it right, as a sentence without its stop. */
  readonly fix: string;
}

export const faultSaid = ({ at, seen, fix }: Fault): string => `${at}: ${seen}. ${fix}.`;

/** `now` and `was` less those that both hold by `key`, one for one. */
function apart<T extends Stands>(now: readonly T[], was: readonly Stands[], key: (s: Stands) => string): readonly [T[], Stands[]] {
  const had = Map.groupBy(was, key);
  return [now.filter((f) => had.get(key(f))?.pop() === undefined), [...had.values()].flat()];
}

/** Those of `now` that are new since `was`: it had neither the same one, anywhere, nor one of the kind in that place. */
export function newSince<T extends Stands>(now: readonly T[], was: readonly Stands[]): T[] {
  const [left, had] = apart(...apart(now, was, (s) => `${s.sign}\n${s.place}`), (s) => s.sign);
  return apart(left, had, (s) => s.place)[0];
}
