// A closed run of straight sides that is a shape PowerPoint has by name, as that shape: a decision's diamond, a
// marker's triangle, a step's arrow. A person drags its corners' handles and its connectors know where to join. The
// corners and the words' area of each are ECMA-376 Part 1's (presetShapeDefinitions.xml). One whose words that area
// does not hold where they stand stays the freeform it was typed as.
import type { Segment } from "../icons/index.ts";
import type { DrawnPart, DrawnShape, Area, Measure, Preset } from "./model.ts";
import { boundsOf } from "./model.ts";
import { pitchOf, sizeOf } from "./svg-words.ts";

type Point = readonly [number, number];
interface Size {
  readonly w: number;
  readonly h: number;
}
interface Named {
  readonly prst: Preset;
  /** Its adjusts, in shares of what PowerPoint measures them by, read from a corner of the points typed; null for none. */
  readonly adj: (s: Size, at: readonly Point[]) => readonly number[];
  readonly corners: (s: Size, adj: readonly number[]) => readonly Point[];
  /** Where its words go. */
  readonly words: (s: Size, adj: readonly number[]) => Area;
}

/** How far a corner typed may stand off the shape's own, over its longer side. */
const NEAR = 0.006;
const whole = ({ w, h }: Size): Area => ({ x: 0, y: 0, w, h });
const inner = (at: readonly Point[], side: "x" | "y"): number[] => at.map((p) => p[side === "x" ? 0 : 1]);
/** The largest value under the box's far side: where a point's head begins. */
const under = (values: readonly number[], end: number): number =>
  Math.max(0, ...values.filter((v) => v < end - NEAR * end));

const NAMED: readonly Named[] = [
  {
    prst: "rect",
    adj: () => [],
    corners: ({ w, h }) => [[0, 0], [w, 0], [w, h], [0, h]],
    words: whole,
  },
  {
    prst: "diamond",
    adj: () => [],
    corners: ({ w, h }) => [[0, h / 2], [w / 2, 0], [w, h / 2], [w / 2, h]],
    words: ({ w, h }) => ({ x: w / 4, y: h / 4, w: w / 2, h: h / 2 }),
  },
  {
    prst: "triangle",
    adj: ({ w, h }, at) => [(at.find((p) => p[1] < NEAR * h)?.[0] ?? w / 2) / w],
    corners: ({ w, h }, [a = 0.5]) => [[0, h], [a * w, 0], [w, h]],
    words: ({ w, h }, [a = 0.5]) => ({ x: (a * w) / 2, y: h / 2, w: w / 2, h: h / 2 }),
  },
  {
    prst: "homePlate",
    adj: ({ w, h }, at) => [(w - under(inner(at, "x"), w)) / Math.min(w, h)],
    corners: ({ w, h }, [a = 0.5]) => {
      const x = w - a * Math.min(w, h);
      return [[0, 0], [x, 0], [w, h / 2], [x, h], [0, h]];
    },
    words: ({ w, h }, [a = 0.5]) => ({ x: 0, y: 0, w: w - (a * Math.min(w, h)) / 2, h }),
  },
  {
    prst: "chevron",
    adj: ({ w, h }, at) => [(w - under(inner(at, "x"), w)) / Math.min(w, h)],
    corners: ({ w, h }, [a = 0.5]) => {
      const d = a * Math.min(w, h);
      return [[0, 0], [w - d, 0], [w, h / 2], [w - d, h], [0, h], [d, h / 2]];
    },
    words: ({ w, h }, [a = 0.5]) => {
      const d = a * Math.min(w, h);
      return { x: d, y: 0, w: Math.max(0, w - 2 * d), h };
    },
  },
  {
    prst: "rightArrow",
    adj: ({ w, h }, at) => [
      Math.abs(1 - (2 * Math.min(...at.filter((p) => p[0] < NEAR * w).map((p) => p[1]))) / h),
      (w - under(inner(at, "x"), w)) / Math.min(w, h),
    ],
    corners: ({ w, h }, [shaft = 0.5, head = 0.5]) => {
      const [x, y] = [w - head * Math.min(w, h), (h * (1 - shaft)) / 2];
      return [[0, y], [x, y], [x, 0], [w, h / 2], [x, h], [x, h - y], [0, h - y]];
    },
    words: ({ w, h }, [shaft = 0.5, head = 0.5]) => {
      const y = (h * (1 - shaft)) / 2;
      return { x: 0, y, w: w - head * Math.min(w, h) * shaft, h: h - 2 * y };
    },
  },
];

/** The corners of one closed run of straight sides, none named twice; null for any other path. */
function cornersOf(segments: readonly Segment[]): Point[] | null {
  if (segments.at(-1)?.[0] !== "Z" || segments[0]?.[0] !== "M") return null;
  const out: Point[] = [];
  for (const [i, s] of segments.slice(0, -1).entries()) {
    if (s[0] === "Z" || s[0] === "C" || (s[0] === "M") !== (i === 0)) return null;
    out.push([s[1], s[2]]);
  }
  const same = (a: Point | undefined, b: Point | undefined): boolean =>
    a !== undefined && b !== undefined && Math.hypot(a[0] - b[0], a[1] - b[1]) < 1e-6;
  return out.filter((p, i) => !same(p, out[(i + 1) % out.length]));
}

/** The points as they stand once their box is turned back `quarters` of the way round, from the box's own corner. */
function turnedBack(points: readonly Point[], s: Size, quarters: number): Point[] {
  return points.map(([x, y]) => {
    if (quarters === 1) return [y, s.w - x];
    if (quarters === 2) return [s.w - x, s.h - y];
    return quarters === 3 ? [s.h - y, x] : [x, y];
  });
}

/** Whether two rounds of corners are one, whichever corner each starts from and whichever way it goes. */
function sameRound(a: readonly Point[], b: readonly Point[], near: number): boolean {
  if (a.length !== b.length) return false;
  const n = a.length;
  const meets = (from: number, step: 1 | -1): boolean =>
    a.every(([x, y], i) => {
      const [u, v] = b[(((from + step * i) % n) + n) % n] ?? [Number.NaN, Number.NaN];
      return Math.abs(x - u) <= near && Math.abs(y - v) <= near;
    });
  return b.some((_, k) => meets(k, 1) || meets(k, -1));
}

const widthOf = (s: DrawnShape, measure: Measure): number =>
  Math.max(0, ...s.words.map((l) => l.runs.reduce((n, r) => n + measure(r), 0)));

/** Whether a shape's words stand near the middle of the area the named shape gives them, with room for each line. */
function holdsWords(s: DrawnShape, area: Area, wide: number, ascent: number): boolean {
  if (s.words.length === 0) return true;
  const high = s.words.reduce((n, l, i) => n + l.lead + pitchOf(ascent, sizeOf(s.words[i - 1] ?? l), sizeOf(l)), 0);
  const off = (x: number, y: number): boolean => Math.abs(x) < 0.05 * s.at.w && Math.abs(y) < 0.02 * s.at.h;
  return wide <= area.w && high <= area.h && off(area.x + area.w / 2 - s.at.w / 2, area.y + area.h / 2 - s.at.h / 2);
}

function named(s: DrawnShape, measure: Measure, ascent: number): DrawnShape {
  if (s.geometry.kind !== "path") return s;
  const typed = cornersOf(s.geometry.segments);
  const box = typed === null ? null : boundsOf(typed);
  if (typed === null || box === null || box.w <= 0 || box.h <= 0) return s;
  const points = typed.map(([x, y]): Point => [x - box.x, y - box.y]);
  for (const quarters of s.words.length > 0 ? [0] : [0, 1, 2, 3]) {
    const size = quarters % 2 === 0 ? { w: box.w, h: box.h } : { w: box.h, h: box.w };
    const at = turnedBack(points, box, quarters);
    for (const n of NAMED) {
      const adj = n.adj(size, at);
      if (!adj.every((x) => x >= 0 && Number.isFinite(x))) continue;
      if (!sameRound(n.corners(size, adj), at, NEAR * Math.max(box.w, box.h))) continue;
      const [area, wide] = [n.words(size, adj), widthOf(s, measure)];
      if (!holdsWords(s, area, wide, ascent)) return s;
      const place = { x: box.x + (box.w - size.w) / 2, y: box.y + (box.h - size.h) / 2, ...size, turn: 90 * quarters };
      return { ...s, at: place, geometry: { kind: "preset", prst: n.prst, adj }, tight: wide > 0.97 * area.w };
    }
  }
  return s;
}

/** The parts with every outline PowerPoint has a shape for as that shape. */
export const presetsOf = (parts: readonly DrawnPart[], measure: Measure, ascent: number): DrawnPart[] =>
  parts.map((p) => {
    if (p.kind === "group") return { ...p, parts: presetsOf(p.parts, measure, ascent) };
    return p.kind === "shape" ? named(p, measure, ascent) : p;
  });
