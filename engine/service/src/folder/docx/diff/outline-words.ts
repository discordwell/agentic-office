// Which numbers typed after a word or a letter are words of their lines, though a list could be numbered so: a bullet
// "- Section 4 covers the gate" speaks of a part of a document, and "- Q3 was wet" of a quarter. The item lines that
// stand together are read at once, as a list is all numbers or all bullets. They are words where the text goes on from
// the number in small letters, where a bullet stands beside them, where they would start a new list at another number
// than 1, and, after a word, where they do not go on from each other or from the number above. Lines among the
// document's own items of that form are never words, nor is an outline of two levels, but where each line of it goes on
// from a word and its number as a sentence does.
import type { BlockLine } from "./line.ts";
import { clauseOf, follows, nearest, type Marked, type Numbered } from "./outline-above.ts";
import { kindOfLabel, shownLabel } from "./lists.ts";
import type { Entry, Seq } from "./seq.ts";

const blockOf = (e: Entry | undefined): BlockLine | null =>
  e?.line.kind === "block" ? e.line : null;
/** An item line's level from 1; null for any other line. */
const itemLevel = (e: Entry | undefined): number | null => {
  const marker = blockOf(e)?.marker ?? null;
  return marker?.m === "item" ? marker.level : null;
};

/** Whether the number follows a word, "Section 4" or "Art. 5", and not a letter it is written on or after. */
const named = (m: Marked): boolean => /^[A-Za-z]{2,}(?:\. ?| )$/u.test(m.clause.prefix);

/** Whether the words go on from the number as a sentence does, in small letters: "Section 4 covers the gate". */
const sentence = (m: Marked): boolean => m.rest[0]?.t === "text" && /^\p{Ll}/u.test(m.rest[0].text);

/** The item lines that stand together at entry `k`, by their entries. */
function together(seq: Seq, k: number): number[] {
  let [first, last] = [k, k];
  while (itemLevel(seq.entries[first - 1]) !== null) first--;
  while (itemLevel(seq.entries[last + 1]) !== null) last++;
  return Array.from({ length: last - first + 1 }, (_, i) => first + i);
}

/** Whether a bullet stands beside `set` at a level of its lines: the document's own, or, after a word, a new one too. */
function besideBullet(seq: Seq, set: readonly Marked[], beside: readonly number[]): boolean {
  const own = new Set(set.map((m) => m.k));
  const levels = new Set(set.map((m) => itemLevel(seq.entries[m.k])));
  const word = set.some(named);
  return beside.some((k) => {
    const e = seq.entries[k];
    if (own.has(k) || !levels.has(itemLevel(e))) return false;
    return e?.base === null ? word : kindOfLabel(shownLabel(e)) === "bullet";
  });
}

/** Whether the lines of `set`, which stand together, are words from their numbers on; `p`: the numbered line above. */
function areWords(seq: Seq, set: readonly Marked[], p: Numbered | null): boolean {
  const [head] = set;
  if (head === undefined) return false;
  const marker = blockOf(seq.entries[head.k])?.marker ?? null;
  if (marker?.m === "heading") return false;
  if (marker === null) return named(head) && sentence(head);
  const beside = together(seq, head.k);
  const { prefix } = head.clause;
  if (beside.some((k) => clauseOf(seq.entries[k])?.clause.prefix === prefix)) return false;
  if (set.some((m) => m.clause.parts.length > 1)) return named(head) && set.every(sentence);
  if (set.some(sentence) || besideBullet(seq, set, beside)) return true;
  const runs = set.every((m, i) => i === 0 || follows((set[i - 1] ?? m).clause, m.clause));
  const above = p?.clause?.prefix === prefix ? p.clause : null;
  if (above === null) return head.clause.parts[0] !== 1 || (named(head) && !runs);
  return named(head) && (p?.heading === true || !runs || !follows(above, head.clause));
}

/** The lines of `group` in the sets that stand together: the item lines of one list, each other line alone. */
function setsOf(seq: Seq, group: readonly Marked[]): Marked[][] {
  const sets: Marked[][] = [];
  let last = -1;
  for (const m of group) {
    if (m.k <= last) sets.at(-1)?.push(m);
    else {
      sets.push([m]);
      last = itemLevel(seq.entries[m.k]) === null ? m.k : (together(seq, m.k).at(-1) ?? m.k);
    }
  }
  return sets;
}

/**
 * The lines of `group`, one prefix's in a run that starts at entry `from`, whose numbers are a list's; the others keep
 * theirs as words. `taken`: the lines their run already took.
 */
export function numbersOf(
  seq: Seq,
  group: readonly Marked[],
  from: number,
  taken: ReadonlyMap<number, Numbered>,
): readonly Marked[] {
  if ((group[0]?.clause.prefix ?? "") === "") return group;
  const above = new Map(taken);
  return setsOf(seq, group).filter((set) => {
    const [head] = set;
    if (head === undefined || areWords(seq, set, nearest(seq, head.k, from, above))) return false;
    for (const { k, clause } of set)
      above.set(k, { clause, parts: clause.parts.length, level: 0, plan: { after: head.k } });
    return true;
  }).flat();
}
