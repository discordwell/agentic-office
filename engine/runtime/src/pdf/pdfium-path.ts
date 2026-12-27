// The outline a stroked path draws, run inside PDFium's worker: how much of each side of the path's own box its
// straight lines draw, whether it closes a curve, and whether it is one line across or down. PDFium's page objects give
// a path's box alone, grown by its stroke, so an arrow's head, a thick rule and a drawn box all look alike without it.
// And the bars a filled path draws apart: a table's rules drawn as one path have the box of the whole table; and whether
// it fills its box, which a letter drawn by its outline does not.
import type { WrappedPdfiumModule } from "@embedpdf/pdfium";
import type { Rect } from "@agentic-office/types";
import type { DisplayMap } from "./pdfium-read.ts";
import type { ObjectsAnswer } from "./pdfium-jobs.ts";

type Outline = NonNullable<ObjectsAnswer[number]["outline"]>;
type Point = readonly [number, number];
type Span = readonly [number, number];

/** A path of more pieces than this is a drawing or a chart, not a box: it is not read. */
const MOST = 2_000;
/** A line lies on a side of the path's box within this many points of it. */
const ON = 0.75;
/** PDFium's segment types: a line, a curve's point (three a curve), a new start. */
const LINE = 0;
const CURVE = 1;

interface Pieces {
  readonly points: Point[];
  readonly lines: (readonly [Point, Point])[];
  readonly closedCurve: boolean;
  /** The points of each part drawn from a start of its own. */
  readonly parts: Point[][];
}

const near = (a: Point, b: Point): boolean => Math.hypot(a[0] - b[0], a[1] - b[1]) <= ON;

/** The path's points in display space, its straight lines, and whether a part of it with a curve ends where it starts. */
function piecesOf(l: WrappedPdfiumModule, obj: number, n: number, map: DisplayMap): Pieces | null {
  const at = l.pdfium.wasmExports.malloc(24);
  const float = (k: number): number => l.pdfium.getValue(at + 4 * k, "float") as number;
  try {
    if (!l.FPDFPageObj_GetMatrix(obj, at)) return null;
    const [a, b, c, d, e, f] = [0, 1, 2, 3, 4, 5].map(float) as [
      number,
      number,
      number,
      number,
      number,
      number,
    ];
    const points: Point[] = [];
    const lines: (readonly [Point, Point])[] = [];
    const parts: Point[][] = [];
    let [start, last, curved, closedCurve] = [null as Point | null, null as Point | null, false, false];
    for (let i = 0; i < n; i++) {
      const s = l.FPDFPath_GetPathSegment(obj, i);
      if (s === 0 || !l.FPDFPathSegment_GetPoint(s, at, at + 4)) return null;
      const [x, y] = [float(0), float(1)];
      const p = map.point(a * x + c * y + e, b * x + d * y + f);
      points.push(p);
      const type = l.FPDFPathSegment_GetType(s);
      if (type === LINE || type === CURVE) parts.at(-1)?.push(p);
      else parts.push([p]);
      if (type === LINE && last !== null) lines.push([last, p]);
      else if (type !== LINE && type !== CURVE) [start, curved] = [p, false];
      if (type === CURVE) curved = true;
      last = p;
      const closes = l.FPDFPathSegment_GetClose(s);
      if (closes && start !== null) lines.push([p, start]);
      if (curved && start !== null && (closes || near(p, start))) closedCurve = true;
    }
    return { points, lines, closedCurve, parts };
  } finally {
    l.pdfium.wasmExports.free(at);
  }
}

/** The four corners of a part of a path as the rectangle they are; null for any other shape. */
function rectOf(points: readonly Point[]): Rect | null {
  const [first, ...rest] = points;
  const last = rest.at(-1);
  const corners = first !== undefined && last !== undefined && rest.length === 4 && near(first, last) ? points.slice(0, 4) : points;
  if (corners.length !== 4) return null;
  const [xs, ys] = [corners.map((p) => p[0]), corners.map((p) => p[1])];
  const [x0, x1, top, bottom] = [Math.min(...xs), Math.max(...xs), Math.min(...ys), Math.max(...ys)];
  const square = corners.every((p, k) => {
    const next = corners[(k + 1) % 4] ?? p;
    return Math.abs(p[0] - next[0]) < 0.01 || Math.abs(p[1] - next[1]) < 0.01;
  });
  return square ? { x0, top, x1, bottom } : null;
}

const inside = (a: Rect, b: Rect): boolean => a.x0 >= b.x0 && a.x1 <= b.x1 && a.top >= b.top && a.bottom <= b.bottom;

function barsIn({ parts }: Pieces): Rect[] | null {
  if (parts.length < 2) return null;
  const bars = parts.map(rectOf);
  if (!bars.every((b) => b !== null)) return null;
  return bars.some((a, i) => bars.some((b, j) => i !== j && inside(a, b))) ? null : bars;
}

/** The share of its box from which on a path fills it: a rectangle with round corners does, a disc and a letter do not. */
const SOLID = 0.92;
/** A path of a few pieces that is narrower or lower than this, in points, is a rule: whether it fills its box is not asked. */
const WIDE = 3;

/** The area of a part of a path, below 0 where it runs the other way round, as a hole does. */
const signedArea = (points: readonly Point[]): number =>
  points.reduce((sum, [x, y], i) => {
    const [nx, ny] = points[(i + 1) % points.length] ?? [x, y];
    return sum + (x * ny - nx * y) / 2;
  }, 0);

function fillsItsBox({ points, parts }: Pieces): boolean {
  const [xs, ys] = [points.map((p) => p[0]), points.map((p) => p[1])];
  const [w, h] = [Math.max(...xs) - Math.min(...xs), Math.max(...ys) - Math.min(...ys)];
  return Math.abs(parts.reduce((sum, p) => sum + signedArea(p), 0)) >= SOLID * w * h;
}

export interface Filled {
  /**
   * The rectangles it draws apart from one another, as a table's rules in one path; null for a path of one part, of any
   * other shape, or with one part inside another, which may be a hole.
   */
  readonly bars: readonly Rect[] | null;
  /** Whether it fills the box it stands in. */
  readonly solid: boolean;
}
/** What a filled path fills; `box`: where it stands. */
export function filledOf(l: WrappedPdfiumModule, obj: number, map: DisplayMap, box: Rect): Filled {
  const n = l.FPDFPath_CountSegments(obj);
  if (n > MOST) return { bars: null, solid: false };
  if (n < 8 && (box.x1 - box.x0 < WIDE || box.bottom - box.top < WIDE)) return { bars: null, solid: true };
  const drawn = piecesOf(l, obj, n, map);
  return drawn === null ? { bars: null, solid: true } : { bars: barsIn(drawn), solid: fillsItsBox(drawn) };
}

/** How much of `side`, a stretch, the spans cover together, 0 to 1; a side of no length is covered. */
function share(side: Span, spans: readonly Span[]): number {
  const length = side[1] - side[0];
  if (length <= ON) return 1;
  let [covered, to] = [0, side[0]];
  for (const [a, b] of [...spans].sort((p, q) => p[0] - q[0])) {
    covered += Math.max(0, b - Math.max(a, to));
    to = Math.max(to, b);
  }
  return Math.min(1, covered / length);
}

/** A path's outline as its lines draw it on the display; null for one of too many pieces, or that PDFium cannot read. */
export function outlineOf(l: WrappedPdfiumModule, obj: number, map: DisplayMap): Outline | null {
  const n = l.FPDFPath_CountSegments(obj);
  const drawn = n < 1 || n > MOST ? null : piecesOf(l, obj, n, map);
  if (drawn === null) return null;
  const [xs, ys] = [drawn.points.map((p) => p[0]), drawn.points.map((p) => p[1])];
  const across: Span = [Math.min(...xs), Math.max(...xs)];
  const down: Span = [Math.min(...ys), Math.max(...ys)];
  // `k` is the axis a side runs along: 0 for the top and the bottom, 1 for the left and the right.
  const on = (k: 0 | 1, at: number): Span[] =>
    drawn.lines.flatMap(([p, q]) => {
      const off = 1 - k;
      if (Math.abs((p[off] ?? 0) - at) > ON || Math.abs((q[off] ?? 0) - at) > ON) return [];
      return [[Math.min(p[k], q[k]), Math.max(p[k], q[k])] as const];
    });
  const flat = across[1] - across[0] <= ON ? "down" : down[1] - down[0] <= ON ? "across" : null;
  return {
    line: flat,
    sides: {
      top: share(across, on(0, down[0])),
      bottom: share(across, on(0, down[1])),
      left: share(down, on(1, across[0])),
      right: share(down, on(1, across[1])),
    },
    closedCurve: drawn.closedCurve,
  };
}
