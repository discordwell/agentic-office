// The spans of a line's new words (TypedSpan): each run of them with the marks the line gives it and, where they stand
// between two looks, the side whose run it copies, so that a look no line shows, such as capitals, goes with the look
// the line does show: words typed at the end of an underlined span take its run, not the next one's.
import type { TypedSpan } from "@agentic-office/types";
import { isWhite, sameLook, sameMarks, wordFrom, type Unit } from "./units.ts";

type Side = NonNullable<TypedSpan["side"]>;

/** Where new words stand in a line's base: in place of units from..to, or put in at `from`, copying the run of `copied`. */
interface Place {
  readonly units: readonly Unit[];
  readonly from: number;
  readonly to: number;
  readonly copied: Unit | null;
}

/**
 * The side each of these units copies, or null where the words they stand after or replace show it alone. `slid`: the
 * looks told their place (Stretch.slid), so they say it too. A copied space at the edge of bold words shows as plain
 * and may be bold, so new words beside one say theirs as well.
 */
export function sidesOf(shown: readonly Unit[], at: Place, slid: boolean): Side[] | null {
  const { units, from, to, copied } = at;
  const [left, right] = [wordFrom(units, from - 1, -1), wordFrom(units, to, 1)];
  const [before, next] = [units[from - 1], units[from]];
  const between = from === to && next?.kind === "text" && next.link === (before?.link ?? null);
  const after = (u: Unit): boolean =>
    between &&
    right !== undefined &&
    sameLook(u, right) &&
    !sameLook(u, left ?? before ?? right);
  const sides = shown.map((u): Side => (after(u) ? "after" : "before"));
  const doubt =
    copied !== null &&
    isWhite(copied) &&
    [left, right].some((w) => w !== undefined && !sameMarks(w.marks, copied.marks));
  return slid || doubt || sides.includes("after") ? sides : null;
}

/** Each run of text and tab units with one set of marks and one side, plain ones too, by offset in the text from `at`. */
export function typedSpans(
  units: readonly Unit[],
  at: number,
  sides: readonly Side[] | null,
): TypedSpan[] {
  const out: TypedSpan[] = [];
  let pos = at;
  for (const [i, u] of units.entries()) {
    const last = out.at(-1);
    const marks = u.kind === "text" || u.kind === "tab" ? [...u.marks].sort() : null;
    const side = sides?.[i];
    const to = pos + u.ch.length;
    const goesOn = last !== undefined && last.to === pos && last.side === side;
    if (marks !== null && goesOn && sameMarks(last.marks, marks))
      out[out.length - 1] = { ...last, to };
    else if (marks !== null)
      out.push({ from: pos, to, marks, ...(side === undefined ? {} : { side }) });
    pos = to;
  }
  return out;
}
