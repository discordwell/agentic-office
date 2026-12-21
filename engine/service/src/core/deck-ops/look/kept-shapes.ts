// A sized group's members stretch with it through its transform, but a picture, an ellipse or a freeform that lies on
// another member, as a badge or an icon lies on its card, keeps its shape and its size, as the words in the group keep
// theirs. It keeps its distance from the nearer edges of the member it lies on (centred there where it was centred),
// and shrinks only where that member gets too small for it and that distance. One that lies on no member is a part of
// the drawing itself, a ring of a diagram or a photo of a pair, and takes the group's stretch as every other member
// does. A kept member's own values are written through the inverse of its groups' new transforms, so the group's
// child space stays as it was.
import type { Box } from "@agentic-office/types";
import type { PieceModel, Xfrm } from "../../pml/index.ts";
import { forward, inside, ownOf, placedAt, sizedTo, turnedOff90, type Own } from "./frame.ts";

/** A member of a sized group: where it sits in the group, the groups that hold it, innermost first, and its box. */
export interface Member {
  readonly path: readonly number[];
  readonly piece: PieceModel;
  readonly chain: readonly Xfrm[];
  readonly box: Box;
}

/** The members of a group at their boxes once the group's own transform is `chain[0]`. */
export function memberBoxes(
  p: PieceModel,
  path: readonly number[],
  chain: readonly Xfrm[],
): Member[] {
  return p.children.flatMap((c, j) => {
    const at = [...path, j];
    const own = ownOf(c, chain);
    const box = own === null ? c.box : forward({ own, groups: chain });
    const inner = c.xfrm === null ? chain : [c.xfrm, ...chain];
    return [{ path: at, piece: c, chain, box }, ...memberBoxes(c, at, inner)];
  });
}

const FIXED = new Set(["ellipse", "custom"]);
const fixed = (p: PieceModel): boolean =>
  p.kind === "picture" || (p.kind !== "group" && FIXED.has(p.geometry ?? ""));
const area = (b: Box): number => b.w * b.h;
/** A hundredth of an inch: a member within it of the middle of the one it lies on is centred there. */
const CENTRED = 9_144;

/** One axis of a kept member and of what it lies on: its start and length, and the span before and after the sizing. */
interface Axis {
  readonly at: number;
  readonly len: number;
  readonly from: readonly [number, number];
  readonly to: readonly [number, number];
}

const gaps = (a: Axis): { lead: number; tail: number; centred: boolean } => {
  const lead = a.at - a.from[0];
  const tail = a.from[0] + a.from[1] - (a.at + a.len);
  return { lead, tail, centred: Math.abs(lead - tail) <= CENTRED };
};

/** The scale, at most 1, at which the member and its distance from the nearer edge still fit the new span. */
function fit(a: Axis): number {
  const g = gaps(a);
  const needed = a.len + (g.centred ? 0 : Math.max(0, Math.min(g.lead, g.tail)));
  return needed <= a.to[1] ? 1 : a.to[1] / needed;
}

/** Where the member's near edge goes at length `len`: centred where it was, else as far from the nearer edge. */
function along(a: Axis, len: number, s: number): number {
  const g = gaps(a);
  if (g.centred) return a.to[0] + (a.to[1] - len) / 2;
  return g.lead <= g.tail ? a.to[0] + g.lead * s : a.to[0] + a.to[1] - g.tail * s - len;
}

/** Each member that keeps its shape, with the own values that keep it, once its group is sized. */
export function keptShapes(members: readonly Member[]): Map<PieceModel, Own> {
  const boxes = new Map(members.map((m) => [m.piece, m.box]));
  const solid = members.filter((m) => m.piece.kind !== "group");
  const out = new Map<PieceModel, Own>();
  // The members it may lie on first: the larger one was, the earlier.
  for (const m of [...solid].sort((a, b) => area(b.piece.box) - area(a.piece.box))) {
    const own = ownOf(m.piece, m.chain);
    if (!fixed(m.piece) || own === null || turnedOff90({ own, groups: m.chain })) continue;
    const b = m.piece.box;
    const on = solid
      .filter((h) => h !== m && area(h.piece.box) > area(b) && inside(b, h.piece.box))
      .sort((p, q) => area(p.piece.box) - area(q.piece.box))[0];
    if (on === undefined) continue;
    const from = on.piece.box;
    const to = boxes.get(on.piece) ?? on.box;
    const x: Axis = { at: b.x, len: b.w, from: [from.x, from.w], to: [to.x, to.w] };
    const y: Axis = { at: b.y, len: b.h, from: [from.y, from.h], to: [to.y, to.h] };
    const s = Math.min(fit(x), fit(y));
    const w = b.w * s;
    const h = b.h * s;
    const sized = sizedTo({ own, groups: m.chain }, w, h);
    const placed = placedAt(
      { own: sized, groups: m.chain },
      Math.round(along(x, w, s)),
      Math.round(along(y, h, s)),
    );
    out.set(m.piece, placed);
    boxes.set(m.piece, forward({ own: placed, groups: m.chain }));
  }
  return out;
}
