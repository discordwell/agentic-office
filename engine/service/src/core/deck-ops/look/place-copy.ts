// A copy placed at its own box (place `copy`): one target, a piece or a group member, copied whole under a new id into
// the same parent at the box the op gives, holding the op's text in the look of its first paragraph, or its own words.
// It is drawn right in front of its target, or of the piece beside it that `over` names. Nothing else moves, so a new
// column of a drawn plan lands where it is written. The target is only read, so a move of it in the same batch does
// not clash. With `on` it goes to a slide's top level instead (place-onto.ts). Guards: on the slide, inside its group,
// whose box grows to hold the copy where the op says so.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, Box, Emu, OpId, PlaceOp } from "@agentic-office/types";
import { inches } from "@agentic-office/types";
import { unitAt } from "../../deck-write/units.ts";
import type { Xfrm } from "../../pml/index.ts";
import { copiedTo, forward, type Placed } from "./frame.ts";
import type { Item } from "./place.ts";
import { planOnto } from "./place-onto.ts";
import { copyGuards } from "./place-guards.ts";
import { declarePlaced } from "./place-write.ts";
import { addCopy, newTexts, takesText, uncopiable, type Copy } from "./row-copy.ts";
import { anchorAt, type PieceUnit } from "./targets.ts";
import type { LookWork } from "./work.ts";

const invalid = (
  index: number,
  field: string,
  problem: string,
  expected: string,
): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path: `ops[${index}].${field}`, problem, expected, didYouMean: null }],
});

/** The piece the copy is drawn right in front of: the one `over` names beside the copied one, else the copied one. */
function pieceUnder(
  w: LookWork,
  over: AnchorId | undefined,
  src: Item,
  index: number,
): PieceUnit | RefusalReason {
  if (over === undefined) return src.u;
  const r = unitAt(w.d.bound, over);
  if (!r.ok) return r.reason;
  const u = r.value;
  const parent = (path: readonly number[]): string => path.slice(0, -1).join(".");
  if (
    (u.kind !== "piece" && u.kind !== "member") ||
    u.slide !== src.u.slide ||
    parent(u.path) !== parent(src.u.path)
  )
    return invalid(
      index,
      "copy.over",
      `{${over}} is not beside {${src.u.anchor}}`,
      "a piece of the copied piece's slide, or of its group where it is in one",
    );
  return u;
}

/**
 * The transform of the top-level group of `src` once its box holds `b` too, its members where they are; null where it
 * holds it already, or is no group of the slide itself, turned or flipped.
 */
function grownGroup(src: Item, b: Box): Xfrm | null {
  const x = src.placed.groups[0];
  const c = x?.child ?? null;
  if (x === undefined || c === null || src.placed.groups.length !== 1 || x.cx <= 0 || x.cy <= 0)
    return null;
  if (x.rot !== 0 || x.flipH || x.flipV) return null;
  const [l, t] = [Math.min(x.x, b.x), Math.min(x.y, b.y)];
  const [r, f] = [Math.max(x.x + x.cx, b.x + b.w), Math.max(x.y + x.cy, b.y + b.h)];
  if (l === x.x && t === x.y && r === x.x + x.cx && f === x.y + x.cy) return null;
  const [sx, sy] = [c.cx / x.cx, c.cy / x.cy];
  const emu = (n: number): Emu => Math.round(n) as Emu;
  return {
    ...x,
    ...{ x: emu(l), y: emu(t), cx: emu(r - l), cy: emu(f - t) },
    child: {
      x: emu(c.x + (l - x.x) * sx),
      y: emu(c.y + (t - x.y) * sy),
      cx: emu((r - l) * sx),
      cy: emu((f - t) * sy),
    },
  };
}

/** The group of `src` written with the transform `to`, or the clash with another op on it. */
function growGroup(w: LookWork, src: Item, to: Xfrm, index: number, id: OpId): RefusalReason | null {
  const { slide, path } = src.u;
  const up = path.slice(0, 1);
  const anchor = anchorAt(w, slide, up);
  const r = anchor === null ? null : unitAt(w.d.bound, anchor);
  if (anchor === null || r === null || !r.ok || r.value.kind !== "piece") return null;
  const u = r.value;
  const clash = w.d.claim(`place:${slide.key}:${up.join(".")}`, index, anchor);
  if (clash !== null) return clash;
  const own = { x: to.x, y: to.y, cx: to.cx, cy: to.cy, rot: to.rot };
  const item: Item = { ...src, u, box0: u.piece.box, placed: { own, groups: [] }, resized: true };
  declarePlaced(w, item, id, to.child);
  return null;
}

export function planCopy(
  w: LookWork,
  op: PlaceOp,
  copy: NonNullable<PlaceOp["copy"]>,
  targets: readonly Item[],
  index: number,
  id: OpId,
): RefusalReason | null {
  if ([op.move, op.size, op.align, op.distribute, op.order, op.row].some((a) => a !== undefined))
    return invalid(index, "copy", "copy with another step", "copy alone");
  const src = targets[0];
  if (src === undefined || targets.length > 1)
    return invalid(index, "targets", `${targets.length} targets`, "one piece to copy");
  if (copy.on !== undefined) return planOnto(w, { ...copy, on: copy.on }, src, index, id);
  const why = uncopiable(src.u.piece);
  if (why !== null)
    return invalid(
      index,
      "targets",
      `{${src.u.anchor}} is ${why}`,
      "a shape, text box, picture or line",
    );
  const texts = newTexts(w, copy.text === null ? [] : [copy.text], index);
  if (!Array.isArray(texts)) return texts;
  if (texts.length > 0 && !takesText(src.u.piece))
    return invalid(
      index,
      "copy.text",
      `{${src.u.anchor}} holds no text`,
      "a piece that holds text",
    );
  const over = pieceUnder(w, copy.over, src, index);
  if ("code" in over) return over;
  const group = copy.grow === true ? grownGroup(src, copy) : null;
  const groups = group === null ? src.placed.groups : [group];
  const own = copiedTo({ ...src.placed, groups }, copy);
  if (own === null) return { code: "unsupported_in_v1", capability: "rotated_resize", anchor: src.u.anchor };
  const placed: Placed = { own, groups };
  const guard = copyGuards(w, src, placed, group);
  if (guard !== null) return guard;
  if (group !== null) {
    const clash = growGroup(w, src, group, index, id);
    if (clash !== null) return clash;
  }
  const c: Copy = { of: src, text: texts[0] ?? null, placed, ...(copy.preset === undefined ? {} : { preset: copy.preset }) };
  addCopy(w, c, id, over);
  const b = forward(placed);
  w.facts.said.push(
    `a copy of {${src.u.anchor}} at x ${inches(b.x)} y ${inches(b.y)} w ${inches(b.w)} h ${inches(b.h)} in; nothing else moved${group === null ? "" : ", and its group's box grew to hold it"}`,
  );
  return null;
}
