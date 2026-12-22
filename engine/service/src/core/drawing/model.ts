// A drawing as native shapes, whatever language it was typed in: rectangles, ovals, lines, freeforms and texts in the
// drawing's own units, y down, each with its colours, its line and its words. A slide's writer (deck-write/drawing)
// puts them on a slide; nothing here names a slide, a deck or a file.
import type { Segment } from "../icons/index.ts";

/** A theme colour by name, or six hex digits, and how much of it covers what is behind, 0 to 1. */
export interface Ink {
  readonly color: { readonly ref: string } | { readonly rgb: string };
  readonly alpha: number;
}

export interface Stroke {
  readonly ink: Ink;
  /** In the drawing's units, as its dashes are. */
  readonly width: number;
  readonly dash: readonly number[];
  readonly round: boolean;
  /** An arrowhead where the line starts, and where it ends. */
  readonly heads: { readonly start: boolean; readonly end: boolean };
}

/** A box before its turn, and the degrees it is turned clockwise about its own centre. */
export interface Place {
  readonly x: number;
  readonly y: number;
  readonly w: number;
  readonly h: number;
  readonly turn: number;
}

export interface Run {
  readonly text: string;
  readonly size: number;
  readonly bold: boolean;
  readonly italic: boolean;
  /** Null: the colour that reads on what is behind the words. */
  readonly ink: Ink | null;
}

/** One line of words, with the space over it past a single line's, in the drawing's units; 0 for the first. */
export interface WordLine {
  readonly runs: readonly Run[];
  readonly lead: number;
}

/** A shape PowerPoint has by name. */
export type Preset = "rect" | "ellipse" | "triangle" | "diamond" | "homePlate" | "chevron" | "rightArrow";

export type Geometry =
  /** `adj`: its adjusts in order, in shares of what PowerPoint measures each by. */
  | { readonly kind: "preset"; readonly prst: Preset; readonly adj?: readonly number[] }
  /** `radius` in the drawing's units. */
  | { readonly kind: "round"; readonly radius: number }
  /** From its box's top left to its bottom right, or, `rising`, from its bottom left to its top right. */
  | { readonly kind: "line"; readonly rising: boolean }
  /** Along the circle its box holds, clockwise, in degrees from three o'clock. */
  | { readonly kind: "arc"; readonly from: number; readonly to: number }
  /** In the drawing's units, from the drawing's own corner. */
  | { readonly kind: "path"; readonly segments: readonly Segment[] };

interface Drawn {
  /** The name its element gives it, `id="oak"`; null for none. */
  readonly name: string | null;
  /** Its element's line in the text typed, from 1. */
  readonly line: number;
}
export interface DrawnShape extends Drawn {
  readonly kind: "shape";
  readonly at: Place;
  readonly geometry: Geometry;
  readonly fill: Ink | null;
  readonly stroke: Stroke | null;
  /** The words set in the middle of it. */
  readonly words: readonly WordLine[];
  /** Its words are nearly as wide as it is, so that a wrap could break them: they stay on their lines. */
  readonly tight?: boolean;
}
export interface DrawnText extends Drawn {
  readonly kind: "text";
  readonly at: Place;
  readonly align: "start" | "middle" | "end";
  readonly words: readonly WordLine[];
  /** The fill of the shape its words stand on; null for none in the drawing. */
  readonly on: Ink | null;
}
export interface DrawnGroup extends Drawn {
  readonly kind: "group";
  readonly parts: readonly DrawnPart[];
}
export type DrawnPart = DrawnShape | DrawnText | DrawnGroup;

export interface Area {
  readonly x: number;
  readonly y: number;
  readonly w: number;
  readonly h: number;
}

export interface Drawing {
  /** The area it is drawn in, where it names one. */
  readonly view: Area | null;
  /** Back to front. */
  readonly parts: readonly DrawnPart[];
  /** Its name and what it shows, where it says them. */
  readonly name: string | null;
  readonly shows: string | null;
  /** What it asks for that no native shape is, each by the line that asks it. */
  readonly left: readonly { readonly line: number; readonly what: string }[];
}

/** How wide a line of words is at its size, in the drawing's units. */
export type Measure = (run: Omit<Run, "ink">) => number;

/** The corners of a box as they stand after its turn. */
function cornersOf(p: Place): (readonly [number, number])[] {
  const r = (p.turn * Math.PI) / 180;
  const [cos, sin] = [Math.cos(r), Math.sin(r)];
  const [cx, cy] = [p.x + p.w / 2, p.y + p.h / 2];
  return [
    [-1, -1],
    [1, -1],
    [1, 1],
    [-1, 1],
  ].map(([i = 0, j = 0]) => {
    const [dx, dy] = [(i * p.w) / 2, (j * p.h) / 2];
    return [cx + dx * cos - dy * sin, cy + dx * sin + dy * cos] as const;
  });
}

/** The upright box round some points; null for none. */
export function boundsOf(points: readonly (readonly [number, number])[]): Area | null {
  if (points.length === 0) return null;
  const [xs, ys] = [points.map((p) => p[0]), points.map((p) => p[1])];
  const [x, y] = [Math.min(...xs), Math.min(...ys)];
  return { x, y, w: Math.max(...xs) - x, h: Math.max(...ys) - y };
}

const pointsOf = (ps: readonly DrawnPart[]): (readonly [number, number])[] =>
  ps.flatMap((p) => (p.kind === "group" ? pointsOf(p.parts) : cornersOf(p.at)));

/** The upright box round everything some parts draw. */
export const partsBounds = (ps: readonly DrawnPart[]): Area | null => boundsOf(pointsOf(ps));

/** The upright box a turned box takes up. */
export const upright = (p: Place): Area => boundsOf(cornersOf(p)) ?? p;
