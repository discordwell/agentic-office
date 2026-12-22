// The tables ao makes in its own look, in a deck that has no table to take one from: their words are at the size the
// slide has room for, no size (the deck's 18 pt) or 20 pt. That size says nothing of the deck's other tables: it makes
// no habit for them, no table departs by it, and the next new table finds its own.
import type { PieceModel } from "../pml/index.ts";
import { STARTER_STYLE_ID } from "../starters/table-style.ts";

type Table = NonNullable<PieceModel["table"]>;

/**
 * The table style of ao's own in the theme's colours, for a deck that has none (deck-write/table/style.ts). Its id is
 * fixed so a replay writes the same bytes and a second table finds the first one's style.
 */
export const THEME_STYLE_ID = "{8F44A2AB-5E0B-4C2A-9D1F-3B6C7E2A9D10}";
const OURS: ReadonlySet<string> = new Set([THEME_STYLE_ID, STARTER_STYLE_ID]);

/** Whether a table style is one ao writes. */
export const ownStyle = (id: string | null | undefined): boolean => OURS.has(id?.toUpperCase() ?? "");

/** The words of a table with room, in points. */
export const LARGE = 20;
const GIVEN: ReadonlySet<number | undefined> = new Set([undefined, LARGE * 100]);

/** Whether the table is in ao's own look with all its words at a size ao gives one. */
export function sizeGiven(t: Table): boolean {
  if (!ownStyle(t.style)) return false;
  const runs = t.rows.flatMap((r) => r.cells.flatMap((c) => c.text.paragraphs.flatMap((p) => p.runs)));
  return runs.every((r) => r.kind !== "text" || GIVEN.has(r.props.size));
}
