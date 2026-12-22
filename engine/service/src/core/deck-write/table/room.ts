// A new table with no box and no text size sent, in the room its place has: a short one's words grow to 20 pt, the
// body text's size at most, and its rows to 0.70 in for one line, so that a table of a few rows does not leave its
// slide half empty; as its rows grow in number the words come back to the size a table's have, then the rows to their
// text's height. Only a table in ao's own look grows so: one that takes the look of a table somebody set keeps that
// table's size and rows (`grows`).
import type { RefusalReason } from "@agentic-office/contracts";
import type { Emu } from "@agentic-office/types";
import { LARGE, sizeGiven } from "../../pieces/own-tables.ts";
import { levelSize, type PieceModel, type SlideModel } from "../../pml/index.ts";
import type { Placed } from "../content-area.ts";
import type { DeckWork } from "../work.ts";
import type { Measured } from "./add.ts";
import { footOver } from "./follow.ts";
import { rowHeights } from "./measure.ts";

const IN = 914_400;
/** What a row may stand taller than its text and its insets need: a row of one line at 20 pt then has 0.70 in. */
export const MOST_AIR: number = 0.27 * IN;
/** Room for less than this a row is left under the table; a row of one line at 20 pt has 0.50 in with it. */
const LEAST_AIR = 0.067 * IN;

/** The larger words are not taken where they stand this much higher: they then wrap many cells onto more lines. */
const MORE_LINES = 1.2;

/**
 * Whether a table of the deck stands as this file makes one: in ao's own look, its words at a size ao gives and no
 * row airier than it makes them, so that nobody set a size for the next table to keep.
 */
export function madeInRoom(w: DeckWork, slide: SlideModel, piece: PieceModel): boolean {
  const table = piece.table;
  if (table === null || !sizeGiven(table)) return false;
  const path = pathTo(slide.pieces, piece);
  if (path === null) return false;
  const need = rowHeights({ deck: w.state.deck, slide, path }, table.cols, 0, w.ctx.fonts);
  return table.rows.every((r, i) => r.h - (need[i] ?? 0) <= MOST_AIR + IN / 100);
}

function pathTo(pieces: readonly PieceModel[], piece: PieceModel): number[] | null {
  for (const [i, p] of pieces.entries()) {
    if (p === piece) return [i];
    const under = pathTo(p.children, piece);
    if (under !== null) return [i, ...under];
  }
  return null;
}

export interface InRoom {
  readonly measured: Measured;
  readonly heights: readonly Emu[];
}

const sum = (xs: readonly number[]): number => xs.reduce((s, x) => s + x, 0);

/** The body text's size where the table goes, which its words do not pass; null where nothing states one. */
function bodySize(w: DeckWork, at: Placed): number | null {
  const ph = at.placeholder;
  return ph === null ? null : levelSize(w.state.deck, at.slide.slide, { piece: ph.path }, 1);
}

/** `asIs` measured at the size a table's words have; `at` measures the table at another. */
export function inRoom(
  w: DeckWork,
  target: Placed,
  asIs: Measured,
  at: (pt: number) => Measured | RefusalReason,
): InRoom {
  const { y, h } = target.box;
  const room = footOver(w, target.slide.slide, y + h) - y;
  const air = (m: Measured): number => (room - sum(m.heights)) / m.heights.length;
  const aired = (m: Measured): InRoom => {
    const each = air(m) < LEAST_AIR ? 0 : Math.floor(Math.min(air(m), MOST_AIR));
    return { measured: m, heights: m.heights.map((x) => (x + each) as Emu) };
  };
  if (!asIs.look.grows || asIs.narrow) return { measured: asIs, heights: asIs.heights };
  if ((bodySize(w, target) ?? LARGE) >= LARGE) {
    const large = at(LARGE);
    const wraps = "code" in large || sum(large.heights) > sum(asIs.heights) * MORE_LINES;
    if (!wraps && !large.narrow && air(large) >= LEAST_AIR) return aired(large);
  }
  return aired(asIs);
}
