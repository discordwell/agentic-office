// Where new shapes go: evenly across an area with a gap between them, as a row, a column or a grid; or as a
// timeline: a line across the area at two fifths of its height, a marker on it at each step's centre, each step's
// first line in a box above the marker and the rest in a box below. All in EMU, rounded down.
import type { AddShapes, Box, Emu } from "@agentic-office/types";

const box = (x: number, y: number, w: number, h: number): Box => ({
  x: Math.round(x) as Emu,
  y: Math.round(y) as Emu,
  w: Math.max(1, Math.floor(w)) as Emu,
  h: Math.max(0, Math.floor(h)) as Emu,
});

/** n boxes across `a`: one row, one column, or a grid of `columns`, row by row; `height` stacks them from its top. */
export function evenly(
  a: Box,
  n: number,
  how: "row" | "column" | "grid",
  columns: number | null,
  gap: number,
  height: number | null = null,
): Box[] {
  const cols =
    how === "row" ? n : how === "column" ? 1 : Math.min(n, columns ?? Math.ceil(Math.sqrt(n)));
  const rows = Math.ceil(n / cols);
  const w = (a.w - (cols - 1) * gap) / cols;
  const h = height ?? (a.h - (rows - 1) * gap) / rows;
  return Array.from({ length: n }, (_, i) =>
    box(a.x + (i % cols) * (w + gap), a.y + Math.floor(i / cols) * (h + gap), w, h),
  );
}

export interface Timeline {
  readonly line: Box;
  readonly markers: readonly Box[];
  readonly above: readonly Box[];
  readonly below: readonly Box[];
}

/** 0.25 in markers; text boxes 0.1 in clear of them. */
const MARKER = 228_600;
const CLEAR = 91_440;

export function timeline(a: Box, n: number, gap: number): Timeline {
  const col = a.w / n;
  const y = a.y + Math.round(a.h * 0.4);
  const centre = (i: number): number => a.x + i * col + col / 2;
  const top = y - MARKER / 2 - CLEAR;
  const bottom = y + MARKER / 2 + CLEAR;
  return {
    line: box(a.x, y, a.w, 0),
    markers: Array.from({ length: n }, (_, i) =>
      box(centre(i) - MARKER / 2, y - MARKER / 2, MARKER, MARKER),
    ),
    above: Array.from({ length: n }, (_, i) =>
      box(a.x + i * col + gap / 2, a.y, col - gap, top - a.y),
    ),
    below: Array.from({ length: n }, (_, i) =>
      box(a.x + i * col + gap / 2, bottom, col - gap, a.y + a.h - bottom),
    ),
  };
}

/** The box that holds them all. */
export function around(boxes: readonly Box[]): Box {
  const x = Math.min(...boxes.map((b) => b.x));
  const y = Math.min(...boxes.map((b) => b.y));
  const r = Math.max(...boxes.map((b) => b.x + b.w));
  const b = Math.max(...boxes.map((q) => q.y + q.h));
  return box(x, y, r - x, b - y);
}

/** The place of shapes that each say their own box, whatever else stands there; null where the op lays one out. */
export function ownBoxes(op: AddShapes): Box | null {
  const boxes = op.shapes.flatMap((s) => (s.box === null ? [] : [s.box]));
  return op.rows !== null || op.arrange !== null || boxes.length === 0 || boxes.length < op.shapes.length ? null : around(boxes);
}
