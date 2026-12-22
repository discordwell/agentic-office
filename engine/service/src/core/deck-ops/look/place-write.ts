// What a placed piece declares: its own values to write, its new box, and the new box of each member a moved or
// resized group carries, since a member's line holds its box. The wire form of a place op is what a refusal's
// corrected call sends back.
import type { Box, Emu, OpId, PlaceOp } from "@agentic-office/types";
import { inches } from "@agentic-office/types";
import type { PieceModel, Xfrm } from "../../pml/index.ts";
import { forward, ownOf } from "./frame.ts";
import type { Item } from "./place.ts";
import { anchorAt } from "./targets.ts";
import type { LookWork } from "./work.ts";

/** The members of a group at their boxes once the group's own transform is `chain[0]`. */
function memberBoxes(
  p: PieceModel,
  path: readonly number[],
  chain: readonly Xfrm[],
): { path: number[]; box: Box }[] {
  return p.children.flatMap((c, j) => {
    const at = [...path, j];
    const own = ownOf(c, chain);
    const box = own === null ? c.box : forward({ own, groups: chain });
    const inner = c.xfrm === null ? chain : [c.xfrm, ...chain];
    return [{ path: at, box }, ...memberBoxes(c, at, inner)];
  });
}

function what(i: Item, after: Box): string {
  const moved = after.x !== i.box0.x || after.y !== i.box0.y;
  const resized = i.resized && (after.w !== i.box0.w || after.h !== i.box0.h);
  const done = moved && resized ? "moved and resized" : resized ? "resized" : "moved";
  return i.centred === null ? done : `${done}, centred in its content area${across(i.centred)}`;
}

/** " (x 0.92 to 12.42 in)": the span a picture was centred across. */
export const across = (area: Box): string =>
  ` (x ${(area.x / 914_400).toFixed(2)} to ${((area.x + area.w) / 914_400).toFixed(2)} in)`;

/** `child`: a group's new child space, where its box grew round members that stay (place-copy.ts). */
export function declarePlaced(
  w: LookWork,
  i: Item,
  id: OpId,
  child: Xfrm["child"] = i.u.piece.xfrm?.child ?? null,
): void {
  const { u, placed } = i;
  const own = placed.own;
  const after = forward(placed);
  const grown = child === (u.piece.xfrm?.child ?? null) ? {} : { child };
  w.piece(u.slide, u.piece).xfrm = { x: own.x, y: own.y, cx: own.cx, cy: own.cy, ...grown };
  w.d.declare({ op: id, anchor: u.anchor, kind: u.kind, text: null, box: after });
  w.facts.pieces.push({ op: id, anchor: u.anchor, before: i.box0, after, what: what(i, after) });
  w.changed(u.slide, u.anchor);
  const x = u.piece.xfrm;
  if (x === null || u.piece.children.length === 0) return;
  const chain = [{ ...x, x: own.x, y: own.y, cx: own.cx, cy: own.cy, child }, ...placed.groups];
  for (const m of memberBoxes(u.piece, u.path, chain)) {
    const anchor = anchorAt(w, u.slide, m.path);
    if (anchor === null) continue;
    w.d.declare({ op: id, anchor, kind: "member", text: null, box: m.box });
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
    ...(op.row === undefined ? {} : { row: op.row }),
    ...(op.copy === undefined
      ? {}
      : {
          copy: {
            x: len(op.copy.x),
            y: len(op.copy.y),
            w: len(op.copy.w),
            h: len(op.copy.h),
            ...(op.copy.text === null ? {} : { text: op.copy.text }),
            ...(op.copy.over === undefined ? {} : { over: op.copy.over }),
            ...(op.copy.grow === true ? { grow: true } : {}),
            ...(op.copy.on === undefined ? {} : { on: op.copy.on }),
          },
        }),
  };
}
