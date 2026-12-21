// Words that run past their box onto nothing: the piece draws no fill or outline that shows the box, and what runs
// past it meets no other piece's ink and stays on the slide. A viewer sees nothing wrong there, so on a piece no save
// changed (the deck's author's, as at ao open) its overflow is no ⚑ to answer (departs.ts), nor on one a save changed
// whose words run no farther past its box than they did at ao open. Nor, on any piece, is an overflow within ao's
// measuring error whose words, drawn that much lower or higher, stay in the box or run onto nothing: the fit cannot
// tell it from words that fit.
import type { FitFact, PieceView } from "@agentic-office/contracts";
import { intersect, isBackground } from "@agentic-office/service/core/fit";
import type { DeckModel, PieceModel } from "@agentic-office/service/core/pml";
import type { Box, Emu } from "@agentic-office/types";
import type { Placed, SlideFit } from "./drawn.ts";

/**
 * Under this, ao's fit cannot tell words past their box from words in it: LibreOffice draws a body's last line up to
 * 0.03 in lower than the fit lays it (measured on ao's starter bodies at 14 to 28 pt against LibreOffice's drawing:
 * 0.009 to 0.030 in lower, more for larger type).
 */
const HAIR = 27_432;

/** Whether a fit's overflow is within ao's measuring error. */
export const hairOver = (fit: FitFact | null): boolean =>
  fit !== null &&
  fit.needs !== null &&
  (fit.status === "may_overflow" || fit.status === "overflows") &&
  fit.needs - fit.has < HAIR;

/** How far a fit's words run past their box; 0 where they fit or the fit names no need. */
const overOf = (fit: FitFact | null): number =>
  fit === null || fit.needs === null ? 0 : Math.max(0, fit.needs - fit.has);

/** How far past its box each of `pieces`' words run, by its anchor. */
export const oversOf = (pieces: readonly PieceView[]): Map<string, number> =>
  new Map(pieces.map((v) => [v.anchor, overOf(v.fit)]));

/** A hundredth of an inch, the least a fault is said to have grown by (faults.ts). */
const GROWN = 9_144;

/**
 * Whether piece `v`'s words run no farther past its box than at ao open, where they then ran onto nothing: `atOpen`,
 * how far each such piece's words ran then, by its anchor.
 */
export const noFarther = (atOpen: ReadonlyMap<string, number> | undefined, v: PieceView): boolean => {
  const was = atOpen?.get(v.anchor);
  return was !== undefined && overOf(v.fit) - was < GROWN;
};

/** The parts of `text` above and below `box`. */
function past(text: Box, box: Box): Box[] {
  const [top, bottom] = [box.y, box.y + box.h];
  const out: Box[] = [];
  if (text.y < top) out.push({ ...text, h: (top - text.y) as Emu });
  if (text.y + text.h > bottom)
    out.push({ ...text, y: bottom as Emu, h: (text.y + text.h - bottom) as Emu });
  return out;
}

/** Whether path `a` is `b` or holds it: a group and its members are one piece's kin. */
const within = (a: readonly number[], b: readonly number[]): boolean =>
  a.length <= b.length && a.every((x, i) => b[i] === x);

/** Whether `parts`, a piece's words past its box, show nothing wrong: the box draws nothing and they meet no ink. */
function unseen(deck: DeckModel, sf: SlideFit, [p, path, e]: Placed, parts: Box[]): boolean {
  if (e === undefined || e.opaque || p.outline) return false;
  const size = { cx: deck.size.cx, cy: deck.size.cy };
  const on = parts.every((b) => b.y >= 0 && b.y + b.h <= size.cy);
  const others = sf.all.flatMap(([, q, f]) => {
    const kin = within(q, path) || within(path, q);
    return f === undefined || f.ink === null || kin || isBackground(f, size) ? [] : [f.ink];
  });
  return on && parts.every((b) => others.every((o) => intersect(b, o) === null));
}

/** The pieces of a fitted slide whose words run past their box onto nothing. */
export function ontoNothing(deck: DeckModel, sf: SlideFit): Set<PieceModel> {
  const out = new Set<PieceModel>();
  for (const piece of sf.all) {
    const e = piece[2];
    if (e === undefined || e.text === null) continue;
    const parts = past(e.text, e.box);
    if (parts.length > 0 && unseen(deck, sf, piece, parts)) out.add(piece[0]);
  }
  return out;
}

/** The pieces of a fitted slide whose words, drawn a hair lower or higher, stay in their box or run onto nothing. */
export function hairRoom(deck: DeckModel, sf: SlideFit): Set<PieceModel> {
  const out = new Set<PieceModel>();
  for (const piece of sf.all) {
    const e = piece[2];
    if (e === undefined || e.text === null) continue;
    const parts = past({ ...e.text, y: (e.text.y - HAIR) as Emu, h: (e.text.h + 2 * HAIR) as Emu }, e.box);
    if (parts.length === 0 || unseen(deck, sf, piece, parts)) out.add(piece[0]);
  }
  return out;
}
