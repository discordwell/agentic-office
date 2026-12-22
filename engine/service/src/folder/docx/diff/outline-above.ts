// The numbered line a clause number typed on a new line goes on from (outline.ts): the lines the document has, those
// their run already took and a new heading that copies a numbered one, nearest above first.
import type { InlineToken } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { clauseNumber } from "../../../core/styles/typed-numbers.ts";
import { likeOf } from "./like.ts";
import type { Entry, OutlinePlan, Seq } from "./seq.ts";

export type Clause = NonNullable<ReturnType<typeof clauseNumber>>;

export interface Marked {
  readonly k: number;
  readonly label: string;
  readonly clause: Clause;
  /** The line's words after the number. */
  readonly rest: InlineToken[];
}

/**
 * A line a typed number can go on from: its number (null for a new heading's, which the save gives), its number's
 * parts, its list level from 0, and the plan of a line that joins its list.
 */
export interface Numbered {
  readonly clause: Clause | null;
  readonly parts: number;
  readonly level: number;
  readonly plan: OutlinePlan;
  /** A line its run took: its plan starts a new list. */
  readonly starts?: number;
  /** A new heading's: the prefix of the copied heading's number. */
  readonly prefix?: string;
  /** The line is a heading, whose number no item goes on from as the next beside it (outline-words.ts). */
  readonly heading?: true;
}

/**
 * Whether the number `b` goes on from `a` in one outline: its next sibling (C1.2 after C1.1), its first child (C1.1
 * after C1), or the next at a shallower level (C2 after C1.3).
 */
export function follows(a: Clause, b: Clause): boolean {
  if (a.prefix !== b.prefix) return false;
  const [p, q] = [a.parts, b.parts];
  const same = (n: number): boolean => q.slice(0, n).every((x, i) => x === p[i]);
  if (q.length === p.length + 1) return same(p.length) && q.at(-1) === 1;
  if (q.length > p.length) return false;
  return same(q.length - 1) && q.at(-1) === (p[q.length - 1] ?? 0) + 1;
}

/** A list item's or heading's number, when its list's label reads as a clause number; null for a line in a cell. */
export function clauseOf(
  e: Entry | undefined,
): { clause: Clause; level: number; anchor: AnchorId } | null {
  const b = e?.base?.block;
  if (b === undefined || !("list" in b) || b.inCell !== null) return null;
  const clause = b.list?.label === null || b.list === null ? null : clauseNumber(b.list.label);
  return clause === null ? null : { clause, level: b.list?.level ?? 0, anchor: b.anchor };
}

/**
 * The numbered line nearest above entry `k`: a line its run took (`taken`), a new heading of its run (from `from`)
 * that copies a numbered heading, else a line the document has; null for none. A heading with no clause number ends
 * the search: a clause under it goes on from nothing before it.
 */
export function nearest(
  seq: Seq,
  k: number,
  from: number,
  taken: ReadonlyMap<number, Numbered>,
): Numbered | null {
  for (let j = k - 1; j >= 0; j--) {
    const own = taken.get(j);
    if (own !== undefined) return own;
    const e = seq.entries[j];
    if (e?.line.kind !== "block" || e.line.marker?.m !== "heading") {
      const doc = j < from ? clauseOf(e) : null;
      if (doc !== null)
        return {
          clause: doc.clause,
          parts: doc.clause.parts.length,
          level: doc.level,
          plan: { join: doc.anchor },
        };
      continue;
    }
    const doc = clauseOf(e);
    const like = j >= from ? likeOf(seq.entries, j, e.line) : null;
    const model = like === null ? null : clauseOf(seq.entries.find((x) => x.base?.anchor === like));
    if (doc !== null)
      return {
        clause: doc.clause,
        parts: doc.clause.parts.length,
        level: doc.level,
        plan: { join: doc.anchor },
        heading: true,
      };
    return model === null
      ? null
      : {
          clause: null,
          parts: model.clause.parts.length,
          level: model.level,
          plan: { joinNew: j },
          prefix: model.clause.prefix,
        };
  }
  return null;
}
