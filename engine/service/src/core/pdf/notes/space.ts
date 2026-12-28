// Display space to a page's user space, for what a note writes: the inverse of read's toDisplayPoint, through the crop
// box and /Rotate.
import type { PdfBox, Rect } from "@agentic-office/types";
import type { PageModel } from "../read/index.ts";

/** What of a page its display space follows from. */
export type Shown = Pick<PageModel, "boxes" | "rotate">;

/** The page's point of a display point. */
export function userPoint(page: Shown, x: number, top: number): readonly [number, number] {
  const [x0, y0, x1, y1] = page.boxes.crop;
  switch (page.rotate) {
    case 0:
      return [x + x0, y1 - top];
    case 90:
      return [top + x0, x + y0];
    case 180:
      return [x1 - x, top + y0];
    case 270:
      return [x1 - top, y1 - x];
  }
}

/**
 * The /Matrix of an appearance drawn upright as the page is shown, whose /BBox is its display width by height, on a
 * turned page: it turns the drawing with the page, so its box matches the note's turned /Rect and no viewer squashes
 * it to fit; null on a page not turned, where none is needed.
 */
export function turnMatrix(page: Shown): readonly number[] | null {
  if (page.rotate === 0) return null;
  const [ox, oy] = userPoint(page, 0, 0);
  const [rx, ry] = userPoint(page, 1, 0);
  const [ux, uy] = userPoint(page, 0, -1);
  return [rx - ox, ry - oy, ux - ox, uy - oy, 0, 0];
}

/**
 * A sticky note's /Rect for its icon's display box. A viewer draws a text note upright from its /Rect's top left
 * corner in user space, whatever the page's /Rotate (ISO 32000-2 12.5.6.4 and NoRotate, 12.5.3; PDFium does), so
 * that corner goes at the box's top left as the page is shown; on a turned page the box's own corners would put the
 * icon a side's length off.
 */
export function iconRect(page: Shown, r: Rect): PdfBox {
  const [x, y] = userPoint(page, r.x0, r.top);
  return [x, y - (r.bottom - r.top), x + (r.x1 - r.x0), y];
}

/** A display rectangle as the page's user-space box. */
export function userBox(page: Shown, r: Rect): PdfBox {
  const [ax, ay] = userPoint(page, r.x0, r.top);
  const [bx, by] = userPoint(page, r.x1, r.bottom);
  return [Math.min(ax, bx), Math.min(ay, by), Math.max(ax, bx), Math.max(ay, by)];
}

/** Each display rectangle as a quadrilateral of /QuadPoints: its top left, top right, bottom left, bottom right. */
export function userQuads(page: Shown, rects: readonly Rect[]): number[] {
  return rects.flatMap((r) => [
    ...userPoint(page, r.x0, r.top),
    ...userPoint(page, r.x1, r.top),
    ...userPoint(page, r.x0, r.bottom),
    ...userPoint(page, r.x1, r.bottom),
  ]);
}
