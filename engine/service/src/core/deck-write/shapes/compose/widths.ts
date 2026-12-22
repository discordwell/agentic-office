// How wide a line of a composed piece is, from pack 1's advances for the theme's body face: a figure, a timeline's
// date or a badge is set at the largest size at which it stays on one line, with a margin. The advances are the
// face's own, so the margin covers kerning and rounding only: 3%, past the 2% band the fit allows.
import { letterEm, packFace } from "../../../fit/index.ts";
import { masterOf, type SlideModel } from "../../../pml/index.ts";
import { shownFace } from "../../../pieces/shown-face.ts";
import type { DeckWork } from "../../work.ts";

const EMU_PER_PT = 12_700;
/** A line must fit in this share of its width. */
export const ONE_LINE = 0.97;
/**
 * What some programs leave between a Latin letter or a figure and an East Asian one beside it, as a share of the size:
 * a line of both is measured with it, so that it stays one line in those too.
 */
const BETWEEN = 0.25;
/** A face pack 1 lacks: an average advance of this share of the size, so the size errs small. */
const UNKNOWN_EM = 0.62;

/** The face a composed piece's words are drawn in: the one the deck's slides show, or the theme's body face. */
export function bodyFace(w: DeckWork, slide: SlideModel): string {
  return shownFace(w.state.deck, slide.master) ?? masterOf(w.state.deck, slide)?.theme.fonts.minor.latin ?? "Calibri";
}

/** The line's width in EMU at `pt` points: capitals when `caps`, with `spacing` in hundredths of a point per gap. */
export function lineWidth(
  face: string,
  text: string,
  o: {
    readonly bold: boolean;
    readonly pt: number;
    readonly caps?: boolean;
    readonly spacing?: number;
  },
): number {
  const shown = o.caps === true ? text.toUpperCase() : text;
  const f = packFace(face, o.bold, false);
  const em = f?.metrics.unitsPerEm ?? 1;
  let count = 0;
  let units = 0;
  let before: boolean | null = null;
  for (const ch of shown) {
    count++;
    const eastern = letterEm(ch) !== null;
    if (before !== null && before !== eastern) units += em * BETWEEN;
    before = eastern;
    units += f?.metrics.advance(ch.codePointAt(0) ?? 32) ?? em * (letterEm(ch) ?? UNKNOWN_EM);
  }
  const spaced = ((o.spacing ?? 0) / 100) * Math.max(0, count - 1);
  return ((units / em) * o.pt + spaced) * EMU_PER_PT;
}

/** The largest size, at most `most` points and in half points, at which every line fits `width` on one line. */
export function oneLineSize(
  face: string,
  lines: readonly string[],
  width: number,
  bold: boolean,
  most: number,
): number {
  const at100 = Math.max(0, ...lines.map((t) => lineWidth(face, t, { bold, pt: 100 })));
  if (at100 === 0) return most;
  const size = Math.floor(((width * ONE_LINE * 100) / at100) * 2) / 2;
  return Math.max(8, Math.min(most, size));
}
