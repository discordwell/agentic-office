// What a placed piece declares: its own values to write, its new box, and the new box of each member a moved or
// resized group carries, since a member's line holds its box; a resized group's members that keep their shape, as a
// badge on its card does (kept-shapes.ts), get own values of their own. The wire form of a place op is what a
// refusal's corrected call sends back.
import type { Box, Emu, OpId, PlaceOp } from "@agentic-office/types";
import { inches } from "@agentic-office/types";
import type { PieceModel } from "../../pml/index.ts";
import { forward, type Own } from "./frame.ts";
import { keptShapes, memberBoxes } from "./kept-shapes.ts";
import type { Item } from "./place.ts";
import { anchorAt } from "./targets.ts";
import type { LookWork } from "./work.ts";

function what(i: Item, after: Box): string {
  const moved = after.x !== i.box0.x || after.y !== i.box0.y;
  const resized = i.resized && (after.w !== i.box0.w || after.h !== i.box0.h);
  const done = moved && resized ? "moved and resized" : resized ? "resized" : "moved";
  return i.centred === null ? done : `${done}, centred in its content area${across(i.centred)}`;
}

/** " (x 0.92 to 12.42 in)": the span a picture was centred across. */
export const across = (area: Box): string =>
  ` (x ${(area.x / 914_400).toFixed(2)} to ${((area.x + area.w) / 914_400).toFixed(2)} in)`;

export function declarePlaced(w: LookWork, i: Item, id: OpId): void {
  const { u, placed } = i;
  const own = placed.own;
  const after = forward(placed);
  w.piece(u.slide, u.piece).xfrm = { x: own.x, y: own.y, cx: own.cx, cy: own.cy };
  w.d.declare({ op: id, anchor: u.anchor, kind: u.kind, text: null, box: after });
  w.facts.pieces.push({ op: id, anchor: u.anchor, before: i.box0, after, what: what(i, after) });
  w.changed(u.slide, u.anchor);
  const x = u.piece.xfrm;
  if (x === null || u.piece.children.length === 0) return;
  const chain = [{ ...x, x: own.x, y: own.y, cx: own.cx, cy: own.cy }, ...placed.groups];
  const members = memberBoxes(u.piece, u.path, chain);
  const resized = i.resized && (after.w !== i.box0.w || after.h !== i.box0.h);
  const kept = resized ? keptShapes(members) : new Map<PieceModel, Own>();
  for (const m of members) {
    const k = kept.get(m.piece);
    if (k !== undefined) w.piece(u.slide, m.piece).xfrm = { x: k.x, y: k.y, cx: k.cx, cy: k.cy };
    const anchor = anchorAt(w, u.slide, m.path);
    if (anchor === null) continue;
    const box = k === undefined ? m.box : forward({ own: k, groups: m.chain });
    w.d.declare({ op: id, anchor, kind: "member", text: null, box });
    w.changed(u.slide, anchor);
  }
}

const len = (e: Emu): number => inches(e);

/** The op as deck.place's wire sends it: lengths in inches. */
export function placeWire(w: LookWork, op: PlaceOp): Record<string, unknown> & { move?: object } {
  const m = op.move;
  const move =
    m === undefined
      ? undefined
      : "dx" in m
        ? { dx: len(m.dx), dy: len(m.dy) }
        : {
            ...(m.x === null ? {} : { x: len(m.x) }),
            ...(m.y === null ? {} : { y: len(m.y) }),
          };
  const s = op.size;
  return {
    base: w.ctx.base,
    targets: op.targets,
    ...(op.member ? { member: true } : {}),
    ...(move === undefined ? {} : { move }),
    ...(s === undefined
      ? {}
      : {
          size: {
            ...(s.w === null ? {} : { w: len(s.w) }),
            ...(s.h === null ? {} : { h: len(s.h) }),
            ...(s.keepAspect ? { keepAspect: true } : {}),
          },
        }),
    ...(op.align === undefined ? {} : { align: op.align.edge, to: op.align.to }),
    ...(op.distribute === undefined ? {} : { distribute: op.distribute }),
    ...(op.order === undefined ? {} : { order: op.order }),
    ...(op.row === undefined ? {} : { row: { add: op.row.add } }),
    ...(op.copy === undefined
      ? {}
      : {
          copy: {
            x: len(op.copy.x),
            y: len(op.copy.y),
            w: len(op.copy.w),
            h: len(op.copy.h),
            ...(op.copy.text === null ? {} : { text: op.copy.text }),
          },
        }),
  };
}
