// What a shape draws inside its box, on the slide: the paths it fills, as polygons (ECMA-376 Part 1, 20.1.9.15 a:path).
// A preset shape's come from its definition (outlines.generated.json, written by scripts/connection-sites.ts), a
// freeform's from its own a:pathLst. A wheel's wedge, a petal turned or half of a square fills much less than its box,
// so whether two pieces meet, and what lies behind words, is asked of these.
import { wholeEmu, type Box } from "@agentic-office/types";
import { guidesIn, TURN, type GuideForm } from "../connect/guides.ts";
import type { PieceModel } from "../pml/index.ts";
import { apply, type Affine, type Point } from "./geometry.ts";
import presets from "./outlines.generated.json" with { type: "json" };

/** A shape's filled paths as its definition writes them: each one's own width and height, and its steps as words. */
export interface OutlineForm extends GuideForm {
  readonly paths: readonly { readonly w?: number; readonly h?: number; readonly d: string }[];
}

/** Filled paths, each of closed polygons: a point is in a path that an odd number of its polygons' sides go round. */
export type Drawn = readonly (readonly (readonly Point[])[])[];

const PRESETS = presets as unknown as Readonly<Record<string, OutlineForm | undefined>>;
/** Straight pieces a curve is drawn in, and the most of a turn one covers: within 0.01 in on a slide's widest arc. */
const PIECES = 12;
const ARC_STEP = TURN / 60;

const between = (a: number, b: number, t: number): number => a + (b - a) * t;
/** A point along a curve of any degree, by its points in turn (de Casteljau). */
function along(points: readonly Point[], t: number): Point {
  const [first = [0, 0], ...rest] = points;
  if (rest.length === 0) return first;
  return along(rest.map((p, i) => [between(points[i]?.[0] ?? 0, p[0], t), between(points[i]?.[1] ?? 0, p[1], t)]), t);
}

/** An arc's points after its start: angles are those a line from the middle has, on an ellipse too. */
function arcFrom([x, y]: Point, [rx, ry, from, sweep]: readonly number[]): Point[] {
  const at = (a: number): Point => {
    const r = (a / TURN) * 2 * Math.PI;
    const t = Math.atan2((rx ?? 0) * Math.sin(r), (ry ?? 0) * Math.cos(r));
    return [(rx ?? 0) * Math.cos(t), (ry ?? 0) * Math.sin(t)];
  };
  const [start = 0, by = 0] = [from, sweep];
  const [ox, oy] = at(start);
  const n = Math.max(1, Math.ceil(Math.abs(by) / ARC_STEP));
  return Array.from({ length: n }, (_, i) => {
    const [px, py] = at(start + (by * (i + 1)) / n);
    return [x - ox + px, y - oy + py];
  });
}

/** Numbers each step takes. */
const TAKES: Readonly<Record<string, number>> = { M: 2, L: 2, C: 6, Q: 4, A: 4, Z: 0 };

function polygonsOf(d: string, at: (word: string) => number): Point[][] {
  const out: Point[][] = [];
  const words = d.split(" ");
  let open: Point[] = [];
  for (let i = 0; i < words.length; ) {
    const step = words[i] ?? "";
    const n = TAKES[step] ?? 0;
    const v = words.slice(i + 1, i + 1 + n).map(at);
    i += 1 + n;
    if (step === "M" || step === "Z") {
      if (open.length > 2) out.push(open);
      open = step === "M" ? [[v[0] ?? 0, v[1] ?? 0]] : open.slice(0, 1);
      continue;
    }
    const from = open.at(-1) ?? [0, 0];
    if (step === "A") open.push(...arcFrom(from, v));
    else {
      const points: Point[] = [from];
      for (let k = 0; k < n; k += 2) points.push([v[k] ?? 0, v[k + 1] ?? 0]);
      const pieces = step === "L" ? 1 : PIECES;
      for (let k = 1; k <= pieces; k++) open.push(along(points, k / pieces));
    }
  }
  if (open.length > 2) out.push(open);
  return out;
}

/** A box's corners, in turn. */
export const cornersOf = (b: Box): Point[] => [
  [b.x, b.y],
  [b.x + b.w, b.y],
  [b.x + b.w, b.y + b.h],
  [b.x, b.y + b.h],
];

/** What a piece's geometry fills of a box in its own space, on the slide; null where it fills it all, or none is known. */
export function filledOf(
  p: Partial<Pick<PieceModel, "geometry" | "adjusts" | "ownPaths">>,
  box: { readonly x: number; readonly y: number; readonly w: number; readonly h: number },
  toSlide: Affine,
): Drawn | null {
  const form = p.geometry === "custom" ? p.ownPaths : PRESETS[p.geometry ?? "rect"];
  if (form === undefined) return null;
  const at = guidesIn(form, p.adjusts ?? {}, box.w, box.h);
  return form.paths.map(({ w, h, d }) => {
    const [sx, sy] = [w === undefined || w === 0 ? 1 : box.w / w, h === undefined || h === 0 ? 1 : box.h / h];
    return polygonsOf(d, at).map((points) => points.map(([x, y]) => apply(toSlide, [box.x + x * sx, box.y + y * sy])));
  });
}

type Span = readonly [from: number, to: number];

/** The stretches of the level line at `y` that lie in what is drawn, left to right. */
function spansAt(drawn: Drawn, y: number): Span[] {
  const spans: [number, number][] = [];
  for (const path of drawn) {
    const xs: number[] = [];
    for (const points of path)
      points.forEach(([x1, y1], i) => {
        const [x0, y0] = points[i === 0 ? points.length - 1 : i - 1] ?? [x1, y1];
        if (y0 <= y !== y1 <= y) xs.push(between(x0, x1, (y - y0) / (y1 - y0)));
      });
    xs.sort((a, b) => a - b);
    for (let i = 0; i + 1 < xs.length; i += 2) spans.push([xs[i] ?? 0, xs[i + 1] ?? 0]);
  }
  const merged: [number, number][] = [];
  for (const [from, to] of spans.sort((a, b) => a[0] - b[0])) {
    const last = merged.at(-1);
    if (last !== undefined && from <= last[1]) last[1] = Math.max(last[1], to);
    else merged.push([from, to]);
  }
  return merged;
}

const shared = (a: readonly Span[], b: readonly Span[], least = 0): Span[] =>
  a.flatMap(([from, to]) =>
    b.flatMap(([f, t]): Span[] => (Math.min(to, t) - Math.max(from, f) > least ? [[Math.max(from, f), Math.min(to, t)]] : [])),
  );

export const drawsAt = (drawn: Drawn, x: number, y: number): boolean =>
  spansAt(drawn, y).some(([from, to]) => x >= from && x <= to);

/** Where in a line's height its words' ink lies, from the top of its capitals to the foot of its letters. */
const INK = [0.2, 0.8];

/** Whether what is drawn holds a line of words from end to end. */
export const holdsLine = (drawn: Drawn, { x, y, w, h }: Box): boolean =>
  INK.every((share) => spansAt(drawn, y + share * h).some(([from, to]) => from <= x && to >= x + w));

/** Level lines read across a square, or a line of words. */
const ROWS = { square: 4, words: 32 };

/**
 * Where in a box two pieces both draw over a square `least` wide, as strips of that height; null for a piece that draws
 * the whole of the box. Two that only touch, along any slant, share no such square.
 */
export function drawnTogether(a: Drawn | null, b: Drawn | null, within: Box, least: number): Box[] {
  if (a === null && b === null) return [within];
  const step = least / ROWS.square;
  const whole: Span = [within.x, within.x + within.w];
  const rows = Array.from({ length: Math.floor(within.h / step) }, (_, i) => {
    const y = within.y + (i + 0.5) * step;
    return [a, b].reduce<Span[]>((had, d) => (d === null || had.length === 0 ? had : shared(had, spansAt(d, y))), [whole]);
  });
  return rows.slice(0, 1 - ROWS.square).flatMap((_, i) =>
    rows
      .slice(i, i + ROWS.square)
      .reduce((had, row) => shared(had, row, least))
      .map(([from, to]) => ({ x: wholeEmu(from), y: wholeEmu(within.y + i * step), w: wholeEmu(to - from), h: wholeEmu(least) })),
  );
}

/** The bounds of what is drawn in a box, such as a line of words; null where nothing is. */
export function boundsIn(drawn: Drawn, box: Box): Box | null {
  const step = box.h / ROWS.words;
  const rows = Array.from({ length: ROWS.words }, (_, i) =>
    shared(spansAt(drawn, box.y + (i + 0.5) * step), [[box.x, box.x + box.w]]).map((s) => ({ s, i })),
  ).flat();
  if (rows.length === 0) return null;
  const [x, r] = [Math.min(...rows.map(({ s }) => s[0])), Math.max(...rows.map(({ s }) => s[1]))];
  const [top, end] = [rows[0]?.i ?? 0, (rows.at(-1)?.i ?? 0) + 1];
  return { x: wholeEmu(x), y: wholeEmu(box.y + top * step), w: wholeEmu(r - x), h: wholeEmu((end - top) * step) };
}
