// Look words typed with a space alone between them, "centered bold 14 pt", as they are said aloud, where the folder parts
// them by " · ".

const JOINS = /^(?:and|with|plus|&|\+)$/iu;
/** Words whose list goes on past a comma: tab stops and a table's widths. */
const LISTS = /^(?:tabs|widths) /u;
/** The longest look word in words, "cells 12 pt after" and a font's name with its size among them. */
const LONGEST = 9;

/** What the words from one on part into: the look words, and how many words among them are none. */
interface Parted {
  readonly said: readonly string[];
  readonly stray: number;
}
const better = (a: Parted, b: Parted | null): boolean =>
  b === null || a.stray < b.stray || (a.stray === b.stray && a.said.length > b.said.length);

/**
 * The look words `typed` runs together, the most that `read` reads it as, a word that joins two left out; null where some
 * part of it is none, as in a style's name. `read`: the look words that a part says, null for a part that says none.
 * `stray`: a word of none stays, a part of its own, where it stands among as many look words as such words or more and
 * no figure stands after it.
 */
export function runTogether(
  typed: string,
  read: (part: string) => readonly string[] | null,
  stray = false,
): readonly string[] | null {
  const words = typed.split(" ").filter((w) => w !== "");
  // from[k]: the words from the k-th on, parted.
  const from: (Parted | null)[] = words.map(() => null);
  from.push({ said: [], stray: 0 });
  for (let k = words.length - 1; k >= 0; k--) {
    const next = from[k + 1] ?? null;
    let best = k > 0 && JOINS.test(words[k] ?? "") ? next : null;
    for (let end = k + 1; end <= Math.min(words.length, k + LONGEST); end++) {
      const after = from[end] ?? null;
      const part = words.slice(k, end).join(" ");
      if (after === null || (LISTS.test(part) && part.endsWith(","))) continue;
      const said = read(part.replace(/[,;]$/u, ""));
      const whole = said === null ? null : { said: [...said, ...after.said], stray: after.stray };
      if (whole !== null && better(whole, best)) best = whole;
    }
    // A figure after a word of none is that word's, "glow 3 pt", and says nothing of the words' size.
    if (best === null && stray && next !== null && !/^\d/u.test(words[k + 1] ?? ""))
      best = { said: [(words[k] ?? "").replace(/[,;]$/u, ""), ...next.said], stray: next.stray + 1 };
    from[k] = best;
  }
  const all = from[0] ?? null;
  return all === null || all.stray * 2 > all.said.length ? null : all.said;
}
