// A pure reading of a text kept by the text, since a long document's lines are read again at every step of a change, and
// again by the next one. What is kept is bounded, and nobody can tell it is: the same text reads the same.

/** The text on its own, not as a part of the document it was cut from, which it would hold in memory. */
export const apart = (text: string): string => (text.length < 13 ? text : ` ${text}`.slice(1));

const empties: (() => void)[] = [];
/** Has `empty` let go of what a memory keeps whenever all are emptied. */
export const emptiedToo = (empty: () => void): void => void empties.push(empty);
/** Lets go of all that the memories of this process keep. What is asked again is worked out again, and is the same. */
export function emptyMemories(): void {
  for (const empty of empties) empty();
}

/**
 * `read`, its answers kept for the texts asked for last, of `chars` characters or up to twice that. Only for a function
 * of the text alone, whose answer nobody changes.
 */
export function remembering<T>(read: (text: string) => T, chars: number = 1 << 21): (text: string) => T {
  let late = new Map<string, { readonly value: T }>();
  let early = new Map<string, { readonly value: T }>();
  let held = 0;
  emptiedToo(() => ([early, late, held] = [new Map(), new Map(), 0]));
  return (text) => {
    const had = late.get(text);
    if (had !== undefined) return had.value;
    const known = early.get(text) ?? { value: read(text) };
    if (held > chars) [early, late, held] = [late, new Map(), 0];
    late.set(apart(text), known);
    held += text.length + 16;
    return known.value;
  };
}
