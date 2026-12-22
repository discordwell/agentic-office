// A piece's box written back. The place op works in slide space; the file holds a piece's own a:off and a:ext in its
// parent's space. A box asked for on the slide becomes the piece's own values through the inverse of every enclosing
// group's transform, flips and rotation included, so a member of a flipped group moves the way the agent asked. The
// box the effect declares is the forward transform of the values written, which is what the reader computes from
// them.
import type { Box, Emu } from "@agentic-office/types";
import { pieceAt, type PieceModel, type SlideModel, type Xfrm } from "../../pml/index.ts";
import { slideBox } from "../../pml/transform.ts";

/** A piece's own values: offset and extent in its parent's space, and its own rotation in degrees. */
export interface Own {
  readonly x: Emu;
  readonly y: Emu;
  readonly cx: Emu;
  readonly cy: Emu;
  readonly rot: number;
}
/** Where a piece sits: its own values and the transforms of its enclosing groups, innermost first. */
export interface Placed {
  readonly own: Own;
  readonly groups: readonly Xfrm[];
}

/** The transforms of the groups that hold the piece at `path`, innermost first. */
export function groupsOf(slide: SlideModel, path: readonly number[]): Xfrm[] {
  const out: Xfrm[] = [];
  for (let k = path.length - 1; k > 0; k--) {
    const g = pieceAt(slide.pieces, path.slice(0, k));
    if (g?.xfrm != null) out.push(g.xfrm);
  }
  return out;
}

/** A piece's own values: its a:xfrm, or for a placeholder with none, the box its layout gives it. */
export function ownOf(piece: PieceModel, groups: readonly Xfrm[]): Own | null {
  const x = piece.xfrm;
  if (x !== null) return { x: x.x, y: x.y, cx: x.cx, cy: x.cy, rot: x.rot };
  if (piece.boxFrom === "none") return null;
  // A placeholder with no a:xfrm sits at its layout's box; only a top-level one can lack its own.
  return groups.length === 0
    ? { x: piece.box.x, y: piece.box.y, cx: piece.box.w, cy: piece.box.h, rot: 0 }
    : null;
}

export function forward(p: Placed): Box {
  const o = p.own;
  return slideBox({ box: { x: o.x, y: o.y, w: o.cx, h: o.cy }, rot: o.rot }, p.groups);
}

const K = 1_000_000;

/** Where a point of the parent's space lands on the slide. */
function mapPoint(groups: readonly Xfrm[], x: number, y: number): [number, number] {
  const b = slideBox(
    { box: { x: x as Emu, y: y as Emu, w: 0 as Emu, h: 0 as Emu }, rot: 0 },
    groups,
  );
  return [b.x, b.y];
}

/** The linear part of the groups' transform, parent space to slide space, as [[a, b], [c, d]]. */
export function linear(groups: readonly Xfrm[]): [[number, number], [number, number]] {
  if (groups.length === 0)
    return [
      [1, 0],
      [0, 1],
    ];
  const [x0, y0] = mapPoint(groups, 0, 0);
  const [x1, y1] = mapPoint(groups, K, 0);
  const [x2, y2] = mapPoint(groups, 0, K);
  return [
    [(x1 - x0) / K, (x2 - x0) / K],
    [(y1 - y0) / K, (y2 - y0) / K],
  ];
}

function solve(m: [[number, number], [number, number]], dx: number, dy: number): [number, number] {
  const [[a, b], [c, d]] = m;
  const det = a * d - b * c;
  if (det === 0) return [dx, dy];
  return [(d * dx - b * dy) / det, (a * dy - c * dx) / det];
}

/** The own values that put the piece's box on the slide with its top left at (x, y). */
export function placedAt(p: Placed, x: number, y: number): Own {
  const m = linear(p.groups);
  let own = p.own;
  for (let k = 0; k < 3; k++) {
    const b = forward({ own, groups: p.groups });
    if (b.x === x && b.y === y) break;
    const [cx, cy] = solve(m, x - b.x, y - b.y);
    own = { ...own, x: Math.round(own.x + cx) as Emu, y: Math.round(own.y + cy) as Emu };
  }
  return own;
}

const turned = (deg: number): boolean => Math.abs(deg % 90) > 1e-9;

/** Whether the piece or a group that holds it is turned by other than a multiple of 90 degrees. */
export function turnedOff90(p: Placed): boolean {
  return turned(p.own.rot) || p.groups.some((g) => turned(g.rot));
}

/**
 * The own values that give the piece's box size w × h on the slide, its top left kept. Every turn is a multiple of
 * 90 degrees here, so the extent maps to the slide's axes one to one, perhaps swapped.
 */
export function sizedTo(p: Placed, w: number, h: number): Own {
  const [[a, b], [c, d]] = linear(p.groups);
  const r = (p.own.rot * Math.PI) / 180;
  const [cos, sin] = [Math.round(Math.cos(r)), Math.round(Math.sin(r))];
  // The own box's x and y extents after its own turn, then the groups'.
  const a00 = Math.abs(a * cos + b * sin);
  const a01 = Math.abs(-a * sin + b * cos);
  const a10 = Math.abs(c * cos + d * sin);
  const a11 = Math.abs(-c * sin + d * cos);
  const swap = a00 < 1e-9;
  const cx = swap ? h / (a10 || 1) : w / (a00 || 1);
  const cy = swap ? w / (a01 || 1) : h / (a11 || 1);
  const before = forward(p);
  const resized: Placed = {
    own: { ...p.own, cx: Math.round(cx) as Emu, cy: Math.round(cy) as Emu },
    groups: p.groups,
  };
  return placedAt(resized, before.x, before.y);
}

/** Half the hundredth of an inch a read prints a box to: a box placed at an edge as printed is at that edge. */
const PRINTED = 4_572;

/**
 * The own values that put a copy of the piece at the box `at` on the slide. The box of a piece turned by other than a
 * multiple of 90 degrees is the one around its turned corners, so its copy keeps the piece's own size: null where
 * `at` is of another size than that box as printed.
 */
export function copiedTo(p: Placed, at: { readonly x: number; readonly y: number; readonly w: number; readonly h: number }): Own | null {
  if (!turnedOff90(p)) return placedAt({ own: sizedTo(p, at.w, at.h), groups: p.groups }, at.x, at.y);
  const box = forward(p);
  const same = Math.abs(box.w - at.w) <= PRINTED + 1 && Math.abs(box.h - at.h) <= PRINTED + 1;
  return same ? placedAt(p, at.x, at.y) : null;
}

export const inside = (inner: Box, outer: Box): boolean =>
  inner.x >= outer.x - PRINTED &&
  inner.y >= outer.y - PRINTED &&
  inner.x + inner.w <= outer.x + outer.w + PRINTED &&
  inner.y + inner.h <= outer.y + outer.h + PRINTED;

export const sameBox = (a: Box, b: Box): boolean =>
  a.x === b.x && a.y === b.y && a.w === b.w && a.h === b.h;
