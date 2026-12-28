// Words that run past their box onto nothing: the piece draws no fill or outline that shows the box, and what runs
// past it meets no other piece's ink and stays on the slide. A viewer sees nothing wrong there, so where the words run
// no farther past their box than at ao open (the deck's author's) the overflow is no ⚑ to answer (departs.ts): the
// piece's line says how far they run. One a save made keeps its ⚑ at every later save. Nor, on any piece, is an
// overflow within ao's measuring error whose words, drawn that much lower or higher, stay in the box or run onto
// nothing: the fit cannot tell it from words that fit. Nor is a label of one line whose letters stay inside its shape,
// a figure in a small circle or on a thin bar: only the blank over and under them is taller than its text area.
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
const hairOver = (fit: FitFact | null): boolean =>
  fit !== null &&
  fit.needs !== null &&
  (fit.status === "may_overflow" || fit.status === "overflows") &&
  fit.needs - fit.has < HAIR;

/** How far a fit's words run past their box; 0 where they fit or the fit names no need. */
const overOf = (fit: FitFact | null): number =>
  fit === null || fit.needs === null ? 0 : Math.max(0, fit.needs - fit.has);

/** How far past its box a piece's words ran at ao open, in EMU, and whether onto nothing, so with no ⚑. */
export interface OverAtOpen {
  readonly by: number;
  readonly quiet: boolean;
}
/** Those of the pieces whose words did, by their anchors. */
export type OversAtOpen = ReadonlyMap<string, OverAtOpen>;

/** OverAtOpen of piece `v`. */
export const overNow = (v: PieceView, quiet: boolean): OverAtOpen => ({ by: overOf(v.fit), quiet });

const inch = (emu: number): string => (emu / 914_400).toFixed(2);

/**
 * What a piece's line says in place of `fits` where its words run past its box onto nothing: no fault to answer, but
 * the words need more than the box holds. Null within ao's measuring error, or where the fit names no need.
 */
export const pastFact = (fit: FitFact | null): string | null =>
  fit === null || fit.needs === null || fit.needs - fit.has < HAIR
    ? null
    : `${fit.status === "may_overflow" ? "may need" : "needs"} ${inch(fit.needs)} in, ${inch(fit.needs - fit.has)} in past its box onto empty slide`;

/** A hundredth of an inch, the least a fault is said to have grown by (faults.ts). */
const GROWN = 9_144;

/**
 * Whether piece `v`'s words run past its box as at ao open: no farther where they then ran onto nothing, and just as
 * far where they had a ⚑, which goes with the piece they ran onto.
 */
export const asAtOpen = (atOpen: OversAtOpen, v: PieceView): boolean => {
  const was = atOpen.get(v.anchor);
  if (was === undefined) return false;
  const more = overOf(v.fit) - was.by;
  return more < GROWN && (was.quiet || more > -GROWN);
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
function hairRoom(deck: DeckModel, sf: SlideFit): Set<PieceModel> {
  const out = new Set<PieceModel>();
  for (const piece of sf.all) {
    const e = piece[2];
    if (e === undefined || e.text === null) continue;
    const parts = past({ ...e.text, y: (e.text.y - HAIR) as Emu, h: (e.text.h + 2 * HAIR) as Emu }, e.box);
    if (parts.length === 0 || unseen(deck, sf, piece, parts)) out.add(piece[0]);
  }
  return out;
}

/**
 * Whether an overflow of a piece of a fitted slide is none that a viewer sees: one within ao's measuring error that a
 * hair's more room holds, or of one line whose letters all stay inside their shape.
 */
export function withinError(deck: DeckModel, sf: SlideFit): (p: PieceModel, fit: FitFact | null) => boolean {
  const [hair, inside] = [hairRoom(deck, sf), lettersInside(sf)];
  return (p, fit) => (hair.has(p) && hairOver(fit)) || (inside.has(p) && (fit?.status === "overflows" || fit?.status === "may_overflow"));
}

/** The share of a line's height over its capitals, and that its letters end at, with none under the line and with some. */
const INK = { top: 0.18, foot: 0.8, tail: 0.95 } as const;
const BELOW = /[gjpqy\u00e7\u015f\u0163Q,;()[\]{}|/\\_$]/u;
const MARKED_CAPITAL = /\p{Lu}\p{M}/u;
/** Signs that hang at the height of the capitals, as the quotation mark set large over a quotation, and where they end. */
const HUNG = /^[\s"'\u201c\u201d\u2018\u2019*\u00b0]+$/u;
const HUNG_FOOT = 0.5;

/** The part of a line its letters fill. */
export function inkOf(line: Box, words: string): Box {
  const top = MARKED_CAPITAL.test(words.normalize("NFD")) ? 0 : INK.top * line.h;
  const foot = (HUNG.test(words) ? HUNG_FOOT : BELOW.test(words) ? INK.tail : INK.foot) * line.h;
  return { ...line, y: Math.round(line.y + top) as Emu, h: Math.round(foot - top) as Emu };
}

export const wordsIn = (p: PieceModel): string =>
  (p.text?.paragraphs ?? []).flatMap((x) => x.runs.map((r) => (r.kind === "text" || r.kind === "field" ? r.text : ""))).join("");

/** Whether a shape's outline holds all of an area: an oval's corners cut, any other's its box. */
function outlineHolds(p: PieceModel, box: Box, a: Box): boolean {
  const inBox = a.x >= box.x && a.y >= box.y && a.x + a.w <= box.x + box.w && a.y + a.h <= box.y + box.h;
  if (p.geometry !== "ellipse") return inBox;
  const [cx, cy] = [box.x + box.w / 2, box.y + box.h / 2];
  const far = (v: number, w: number, c: number, half: number): number => Math.max(Math.abs(v - c), Math.abs(v + w - c)) / half;
  return far(a.x, a.w, cx, box.w / 2) ** 2 + far(a.y, a.h, cy, box.h / 2) ** 2 <= 1;
}

/** The pieces of a fitted slide that hold one line of words whose letters all stay inside the shape. */
function lettersInside(sf: SlideFit): Set<PieceModel> {
  const out = new Set<PieceModel>();
  for (const [p, , e] of sf.all) {
    const [line, second] = e?.words ?? [];
    if (e === undefined || line === undefined || second !== undefined || p.kind === "table") continue;
    if (outlineHolds(p, e.box, inkOf(line, wordsIn(p)))) out.add(p);
  }
  return out;
}
