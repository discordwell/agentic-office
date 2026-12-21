// The closed boxes a page's drawn lines make: each region its horizontal and vertical lines close on all four
// sides with no line across it, a table's cell or a box drawn alone. A grid drawn as separate lines is found
// whole; one path that draws many lines reaches the reader as its outer box only (PDFium's objects give a path's
// bounds), so its inner lines are not seen.
import type { Rect } from "@agentic-office/types";
import type { Drawn } from "./model.ts";

/** How far apart two lines' positions may be and still be one, in points. */
export const SLACK = 1.6;
/** Thicker than this, a stroke is a shape's side, not a line. */
const THIN = 3;

/** A line along one axis: `at` across it, from `from` to `to` along it. */
export interface Seg {
  at: number;
  from: number;
  to: number;
}

/** Collinear pieces that touch or overlap joined into one line. */
function joined(segs: readonly Seg[]): Seg[] {
  const out: Seg[] = [];
  for (const s of [...segs].sort((a, b) => a.at - b.at || a.from - b.from)) {
    // Sorted by position first, a piece may start before one kept within SLACK of it: it joins only where they meet.
    const near = out.findLast(
      (o) => Math.abs(o.at - s.at) <= SLACK && s.from <= o.to + 2 && s.to >= o.from - 2,
    );
    if (near === undefined) out.push({ ...s });
    else [near.from, near.to] = [Math.min(near.from, s.from), Math.max(near.to, s.to)];
  }
  return out;
}

/** The page's ruled lines, across (h) and down (v), collinear pieces that meet joined into one. */
export function segmentsOf(strokes: readonly Rect[]): { readonly h: Seg[]; readonly v: Seg[] } {
  const h: Seg[] = [];
  const v: Seg[] = [];
  for (const r of strokes) {
    const [w, t] = [r.x1 - r.x0, r.bottom - r.top];
    if (t <= THIN && w > t) h.push({ at: (r.top + r.bottom) / 2, from: r.x0, to: r.x1 });
    else if (w <= THIN && t > w) v.push({ at: (r.x0 + r.x1) / 2, from: r.top, to: r.bottom });
  }
  return { h: joined(h), v: joined(v) };
}

/** Positions within SLACK of the one before them dropped. */
function distinct(values: readonly number[]): number[] {
  const out: number[] = [];
  for (const v of [...values].sort((a, b) => a - b)) {
    const last = out.at(-1);
    if (last === undefined || v - last > SLACK) out.push(v);
  }
  return out;
}

/** Lines by their position rounded to a point, so a test reads only the few within SLACK of it. */
type Lines = ReadonlyMap<number, readonly Seg[]>;

function indexed(segs: readonly Seg[]): Lines {
  const out = new Map<number, Seg[]>();
  for (const s of segs) {
    const k = Math.round(s.at);
    const at = out.get(k);
    if (at === undefined) out.set(k, [s]);
    else at.push(s);
  }
  return out;
}

function drawn(segs: Lines, at: number, from: number, to: number): boolean {
  const k = Math.round(at);
  for (let j = k - 2; j <= k + 2; j++)
    for (const s of segs.get(j) ?? [])
      if (Math.abs(s.at - at) <= SLACK && s.from <= from + SLACK && s.to >= to - SLACK) return true;
  return false;
}

/** Union-find over grid squares keyed `row * columns + column`. */
function rootOf(parent: number[], k: number): number {
  let r = k;
  while (parent[r] !== r) {
    const up = parent[r] ?? r;
    parent[r] = parent[up] ?? up;
    r = up;
  }
  return r;
}

/** Each region of grid squares that no line parts, as the squares it holds. */
function regions(h: Lines, v: Lines, ys: number[], xs: number[]): number[][] {
  const [rows, cols] = [ys.length - 1, xs.length - 1];
  const parent = Array.from({ length: rows * cols }, (_, k) => k);
  const join = (a: number, b: number): void => {
    parent[rootOf(parent, a)] = rootOf(parent, b);
  };
  for (let i = 0; i < rows; i++)
    for (let j = 0; j < cols; j++) {
      const [x0, x1, y0, y1] = [xs[j] ?? 0, xs[j + 1] ?? 0, ys[i] ?? 0, ys[i + 1] ?? 0];
      if (j + 1 < cols && !drawn(v, x1, y0, y1)) join(i * cols + j, i * cols + j + 1);
      if (i + 1 < rows && !drawn(h, y1, x0, x1)) join(i * cols + j, (i + 1) * cols + j);
    }
  const groups = new Map<number, number[]>();
  for (let k = 0; k < rows * cols; k++) {
    const r = rootOf(parent, k);
    const g = groups.get(r);
    if (g === undefined) groups.set(r, [k]);
    else g.push(k);
  }
  return [...groups.values()];
}

/** More grid squares than this is a drawing, a chart's, not a form's boxes: none are read. */
const MOST = 20_000;

/**
 * The closed boxes the page's drawn lines make, in display space, top to bottom and left to right. The box around
 * strokes that close none, as an arrow's head, is not of its lines.
 */
export function cellsOf(strokes: readonly (Rect & Pick<Drawn, "open">)[]): Rect[] {
  const segs = segmentsOf(strokes.filter((s) => s.open !== true));
  const ys = distinct(segs.h.map((s) => s.at));
  const xs = distinct(segs.v.map((s) => s.at));
  if (ys.length < 2 || xs.length < 2 || ys.length * xs.length > MOST) return [];
  const [h, v] = [indexed(segs.h), indexed(segs.v)];
  const cols = xs.length - 1;
  const out: Rect[] = [];
  for (const g of regions(h, v, ys, xs)) {
    let [i0, i1, j0, j1] = [Infinity, -1, Infinity, -1];
    for (const k of g) {
      const [i, j] = [Math.floor(k / cols), k % cols];
      [i0, i1, j0, j1] = [Math.min(i0, i), Math.max(i1, i), Math.min(j0, j), Math.max(j1, j)];
    }
    if (g.length !== (i1 - i0 + 1) * (j1 - j0 + 1)) continue;
    const r = { x0: xs[j0] ?? 0, top: ys[i0] ?? 0, x1: xs[j1 + 1] ?? 0, bottom: ys[i1 + 1] ?? 0 };
    const closed =
      drawn(h, r.top, r.x0, r.x1) &&
      drawn(h, r.bottom, r.x0, r.x1) &&
      drawn(v, r.x0, r.top, r.bottom) &&
      drawn(v, r.x1, r.top, r.bottom);
    if (closed) out.push(r);
  }
  return out.sort((a, b) => a.top - b.top || a.x0 - b.x0);
}
