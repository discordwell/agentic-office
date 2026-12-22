// A piece's `link https://…`, where a click on the shape or picture leads: given, led elsewhere or taken off by the
// piece's line, and given to a new piece once the save has made it.
import { change, type At, type Change } from "./change.ts";

const LINK = /^link (\S.*)$/u;

/** Where a line's facts say a click on its piece leads; "" for nowhere. */
export const linkIn = (facts: readonly string[]): string =>
  facts.flatMap((f) => LINK.exec(f)?.[1] ?? [])[0] ?? "";

/** The piece whose link changes: its anchor and name, or what stands for them until its add has run (`after`). */
export interface Linked {
  readonly anchor: string;
  readonly expect: string;
  readonly slide: string;
  /** How the receipt names it. */
  readonly name: string;
  readonly after?: string;
}

/** The change that turns the link a piece has, `was`, to the one its line gives, `now`; none where they are one. */
export function linkChanges(at: At, p: Linked, was: string, now: string): Change[] {
  if (was === now) return [];
  const what =
    now === ""
      ? `${p.name} link to ${was} taken off`
      : `${p.name} link: ${was === "" ? "" : `${was} → `}${now}`;
  const op = { anchor: p.anchor, expect: p.expect, link: now };
  return [change(at, what, "deck.picture", op, [p.anchor], p.slide, p.after)];
}

/** What a change of a link leaves on its piece's line; null for a change of anything else. */
export const linkSet = (c: Change): string | null =>
  c.tool === "deck.picture" && typeof c.op.link === "string" ? c.op.link : null;
