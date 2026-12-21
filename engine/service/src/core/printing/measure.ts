// How wide a column prints and a text runs, in points, and whether a cell holds something: what the estimate of a
// sheet's printing (estimate.ts) is made of.
import { packFace } from "../fit/fonts.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../sml/index.ts";

export const DIGIT_PX = 8;
/**
 * Excel on Windows' Calibri 11 digit, and about LibreOffice's: a sheet set one page wide shrinks less there, so its
 * rows print taller and can take a page more down.
 */
export const NARROW_DIGIT_PX = 7;
export const PT_PER_PX = 0.75;
/** Room Excel leaves around a cell's text, in points (fitted to the scales Excel prints at). */
const TEXT_PAD = 2;

export const columnPoints = (
  sheet: SheetModel,
  col: number,
  digit: number = DIGIT_PX,
): number => {
  const c = sheet.cols.get(col);
  if (c?.hidden === true) return 0;
  const w = c?.size ?? sheet.defaultWidth;
  return Math.trunc(((256 * w + Math.trunc(128 / digit)) / 256) * digit) * PT_PER_PX;
};

/** A text's width in points in its cell's font, with Calibri's advances for a face the pack lacks. */
export function textPoints(model: WorkbookModel, c: CellModel, text: string): number {
  const font = model.styles.classOf(c.xf)?.font;
  const face = packFace(font?.name ?? "Calibri", font?.bold ?? false, font?.italic ?? false);
  const m = (face ?? packFace("Calibri", false, false))?.metrics;
  if (m === undefined) return 0;
  let units = 0;
  for (const ch of text) units += m.advance(ch.codePointAt(0) ?? 32) ?? m.advance(48) ?? 0;
  return (units / m.unitsPerEm) * (font?.size ?? 11) + TEXT_PAD;
}

/** Whether a cell holds something: a value or a formula, its own or a spill's. */
export const holds = (c: CellModel | undefined): boolean =>
  c !== undefined && (c.input.kind !== "empty" || c.cached !== null);
