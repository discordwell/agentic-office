// Marks drawn over a page render: an outline round each field, note or block with its anchor written in it or beside
// it where nothing is drawn, never a fill, so a mark hides nothing it marks: a value that fits its box shows whole.
import type { Rect } from "@agentic-office/types";
import { GLYPH, inks } from "./glyphs.ts";
import type { Pixels } from "./png.ts";

export type MarkKind = "field" | "note" | "block" | "mark";
const COLORS: Readonly<Record<MarkKind, readonly [number, number, number]>> = {
  field: [0x1a, 0x5f, 0xd0],
  note: [0xc8, 0x55, 0x00],
  block: [0x10, 0x80, 0x3c],
  mark: [0xb0, 0x10, 0x10],
};

/** How display-space points map to the image's pixels. */
export interface Frame {
  readonly clip: Rect;
  readonly scale: number;
}

function paint(p: Pixels, x: number, y: number, rgb: readonly [number, number, number]): void {
  if (x < 0 || y < 0 || x >= p.width || y >= p.height) return;
  const i = (Math.round(y) * p.width + Math.round(x)) * 3;
  p.rgb[i] = rgb[0];
  p.rgb[i + 1] = rgb[1];
  p.rgb[i + 2] = rgb[2];
}

function outline(
  p: Pixels,
  r: Rect,
  f: Frame,
  rgb: readonly [number, number, number],
  width: number,
): void {
  const x0 = Math.round((r.x0 - f.clip.x0) * f.scale);
  const x1 = Math.round((r.x1 - f.clip.x0) * f.scale);
  const y0 = Math.round((r.top - f.clip.top) * f.scale);
  const y1 = Math.round((r.bottom - f.clip.top) * f.scale);
  for (let k = 0; k < width; k++) {
    for (let x = x0 - k; x <= x1 + k; x++) {
      paint(p, x, y0 - k, rgb);
      paint(p, x, y1 + k, rgb);
    }
    for (let y = y0 - k; y <= y1 + k; y++) {
      paint(p, x0 - k, y, rgb);
      paint(p, x1 + k, y, rgb);
    }
  }
}

function label(
  p: Pixels,
  text: string,
  x: number,
  y: number,
  rgb: readonly [number, number, number],
  size: number,
): void {
  // An anchor and its braces are ASCII, one UTF-16 unit a character.
  text.split("").forEach((ch, i) => {
    const left = x + i * (GLYPH.width + GLYPH.gap) * size;
    for (let gy = 0; gy < GLYPH.height; gy++)
      for (let gx = 0; gx < GLYPH.width; gx++)
        if (inks(ch, gx, gy))
          for (let dy = 0; dy < size; dy++)
            for (let dx = 0; dx < size; dx++)
              paint(p, left + gx * size + dx, y + gy * size + dy, rgb);
  });
}

/** How many of the pixels in a region are inked: darker than light grey. */
function inkIn(p: Pixels, x0: number, y0: number, x1: number, y1: number): number {
  let n = 0;
  for (let y = Math.max(0, y0); y < Math.min(p.height, y1); y++)
    for (let x = Math.max(0, x0); x < Math.min(p.width, x1); x++) {
      const i = (y * p.width + x) * 3;
      if ((p.rgb[i] ?? 255) + (p.rgb[i + 1] ?? 255) + (p.rgb[i + 2] ?? 255) < 600) n++;
    }
  return n;
}

/**
 * Where a mark's `{anchor}` goes: inside its own box, at the end its value leaves clear, when the box holds it; else
 * above the box's top left corner, or below it at the image's top edge. Set above every box, a table row's anchor
 * would sit in the row above and send a reader of the picture to the wrong row.
 */
interface Box {
  readonly x0: number;
  readonly y0: number;
  readonly x1: number;
  readonly y1: number;
}
const meets = (a: Box, b: Box): boolean => a.x0 < b.x1 && b.x0 < a.x1 && a.y0 < b.y1 && b.y0 < a.y1;

/** The page as drawn before any mark, and the anchors set on it so far. */
interface Drawn {
  readonly page: Pixels;
  readonly set: Box[];
}
/** Whether a region holds nothing the page draws, no value, text or line, and no anchor already set. */
const clearIn = (d: Drawn, b: Box): boolean =>
  inkIn(d.page, b.x0, b.y0, b.x1, b.y1) === 0 && !d.set.some((s) => meets(s, b));

/** The anchor inside the box at an end its value leaves clear, the left first; null when no end is clear. */
function inside(p: Drawn, box: Box, text: string, size: number): Box | null {
  const w = text.length * (GLYPH.width + GLYPH.gap) * size;
  const h = GLYPH.height * size;
  if (box.y1 - box.y0 < h || box.x1 - box.x0 < w + 4 * size) return null;
  const y0 = Math.round((box.y0 + box.y1 - h) / 2);
  const ends = [box.x0 + 2 * size, box.x1 - 2 * size - w].map((x0) => ({
    x0,
    y0,
    x1: x0 + w,
    y1: y0 + h,
  }));
  return ends.find((b) => clearIn(p, b)) ?? null;
}

/** The anchor's places inside the box at the small size: along its top, its middle and its bottom, from the left. */
function places(box: Box, text: string): Box[] {
  const w = text.length * (GLYPH.width + GLYPH.gap);
  const h = GLYPH.height;
  if (box.y1 - box.y0 < h + 2 || box.x1 - box.x0 < w + 4) return [];
  const rows = [box.y0 + 2, Math.round((box.y0 + box.y1 - h) / 2), box.y1 - h - 1];
  const out: Box[] = [];
  for (const y0 of rows)
    for (let x0 = box.x0 + 2; x0 + w <= box.x1 - 2; x0 += GLYPH.width)
      out.push({ x0, y0, x1: x0 + w, y1: y0 + h });
  return out;
}

/** Of the box's two ends at the small size, the one with less drawn in it; null when the box cannot hold it. */
function leastInked(p: Drawn, box: Box, text: string): Box | null {
  const w = text.length * (GLYPH.width + GLYPH.gap);
  const h = GLYPH.height;
  if (box.y1 - box.y0 < h || box.x1 - box.x0 < w + 4) return null;
  const y0 = Math.round((box.y0 + box.y1 - h) / 2);
  const ends = [box.x1 - 2 - w, box.x0 + 2].map((x0) => ({ x0, y0, x1: x0 + w, y1: y0 + h }));
  const ink = ends.map((b) => inkIn(p.page, b.x0, b.y0, b.x1, b.y1));
  return (ink[1] ?? 0) < (ink[0] ?? 0) ? (ends[1] ?? null) : (ends[0] ?? null);
}

/**
 * Where a mark's `{anchor}` goes and at what size, the first place clear of everything drawn: inside its own box, at an
 * end its value leaves clear; above its top left corner (below it at the image's top edge); inside at half the size,
 * anywhere along its top, middle or bottom; under the box; after its right edge; before its left edge; beside either
 * edge at half the size. A place outside the box keeps out of every other box: set above every box, a table row's
 * anchor would sit in the row above and send a reader of the picture to the wrong row. With no clear place, outside
 * the box over the words there where no other box is; and boxed in on every side, inside its own box at half the
 * size, at the end with less of its value.
 */
function labelAt(
  p: Drawn,
  box: Box,
  others: readonly Box[],
  text: string,
  size: number,
): { readonly x: number; readonly y: number; readonly size: number } {
  const own = inside(p, box, text, size);
  if (own !== null) return { x: own.x0, y: own.y0, size };
  const w = text.length * (GLYPH.width + GLYPH.gap) * size;
  const h = GLYPH.height * size + 2;
  const top = box.y0 - h - size;
  const at = (x0: number, y0: number): Box => ({ x0, y0, x1: x0 + w, y1: y0 + h });
  const apart = (b: Box): boolean =>
    b.x0 >= 0 &&
    b.y0 >= 0 &&
    b.x1 <= p.page.width &&
    b.y1 <= p.page.height &&
    !others.some((o) => o !== box && meets(o, b)) &&
    !p.set.some((s) => meets(s, b));
  const free = (b: Box): boolean => apart(b) && clearIn(p, b);
  const above = at(box.x0, top < 0 ? box.y1 + size + 2 : top);
  if (free(above)) return { x: above.x0, y: above.y0, size };
  const small = places(box, text).find((b) => clearIn(p, b));
  if (small !== undefined) return { x: small.x0, y: small.y0, size: 1 };
  const mid = (tall: number): number => Math.round((box.y0 + box.y1 - tall) / 2);
  const under = at(box.x0, box.y1 + size + 2);
  const after = at(box.x1 + 2 * size, mid(h));
  const before = at(box.x0 - w - 2 * size, mid(h));
  const outside = [under, after, before].find(free);
  if (outside !== undefined) return { x: outside.x0, y: outside.y0, size };
  const w1 = w / size;
  const h1 = GLYPH.height + 2;
  const beside = [box.x1 + 2, box.x0 - w1 - 2]
    .map((x0) => ({ x0, y0: mid(h1), x1: x0 + w1, y1: mid(h1) + h1 }))
    .find(free);
  if (beside !== undefined) return { x: beside.x0, y: beside.y0, size: 1 };
  const over = [above, under, after, before].find(apart);
  if (over !== undefined) return { x: over.x0, y: over.y0, size };
  const last = leastInked(p, box, text);
  return last === null ? { x: above.x0, y: above.y0, size } : { x: last.x0, y: last.y0, size: 1 };
}

/** Each mark's outline, then `{anchor}` where labelAt puts it. */
export function drawMarks(
  p: Pixels,
  f: Frame,
  marks: readonly { readonly anchor: string; readonly kind: MarkKind; readonly rect: Rect }[],
): void {
  const size = p.width >= 900 || p.height >= 900 ? 2 : 1;
  const px = (v: number, from: number): number => Math.round((v - from) * f.scale);
  const boxes = marks.map((m) => ({
    x0: px(m.rect.x0, f.clip.x0),
    y0: px(m.rect.top, f.clip.top),
    x1: px(m.rect.x1, f.clip.x0),
    y1: px(m.rect.bottom, f.clip.top),
  }));
  const drawn: Drawn = { page: { ...p, rgb: p.rgb.slice() }, set: [] };
  for (const m of marks) outline(p, m.rect, f, COLORS[m.kind], size);
  marks.forEach((m, i) => {
    const box = boxes[i];
    if (box === undefined) return;
    const text = `{${m.anchor}}`;
    const at = labelAt(drawn, box, boxes, text, size);
    const w = text.length * (GLYPH.width + GLYPH.gap) * at.size;
    drawn.set.push({ x0: at.x, y0: at.y, x1: at.x + w, y1: at.y + GLYPH.height * at.size });
    label(p, text, at.x, at.y, COLORS[m.kind], at.size);
  });
}
