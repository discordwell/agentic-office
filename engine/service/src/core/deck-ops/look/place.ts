// place: pieces moved, sized, aligned, distributed and restacked, in that order, each step on the boxes the step
// before left, or a row added to, alone (place-row.ts); a lone picture sized with no x is centred across its content
// area (pieces/aside.ts). Work is in slide space; each box is written back as the piece's own a:off and a:ext through
// the inverse of its groups' transforms (frame.ts). A group member is placed only with member: true; a bullet group
// shares its box and is never placed; guards run on the final boxes (place-guards.ts), and its group grows to hold a
// member moved out of it (grow.ts).
import type { RefusalReason } from "@agentic-office/contracts";
import type { Box, Emu, OpId, PlaceOp } from "@agentic-office/types";
import { inches } from "@agentic-office/types";
import { centredX, loneArea } from "../../pieces/aside.ts";
import { pieceAt } from "../../pml/index.ts";
import { captionsFollow } from "./caption.ts";
import {
  forward,
  groupsOf,
  ownOf,
  placedAt,
  sameBox,
  sizedTo,
  turnedOff90,
  type Placed,
} from "./frame.ts";
import { wrongUnit } from "../../deck-write/target.ts";
import { offSlide } from "./place-guards.ts";
import { declarePlaced, placeWire } from "./place-write.ts";
import { planCopy } from "./place-copy.ts";
import { planRow } from "./place-row.ts";
import { restack } from "./order.ts";
import { outerGroup, pieceTarget, type PieceUnit } from "./targets.ts";
import type { LookWork } from "./work.ts";

export interface Item {
  readonly u: PieceUnit;
  readonly box0: Box;
  placed: Placed;
  resized: boolean;
  /** The content area a lone picture was centred across. */
  centred: Box | null;
}

const invalid = (
  index: number,
  field: string,
  problem: string,
  expected: string,
): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path: `ops[${index}].${field}`, problem, expected, didYouMean: null }],
});

function groupMember(w: LookWork, op: PlaceOp, u: PieceUnit): RefusalReason {
  const g = outerGroup(w, u);
  const wire = placeWire(w, op);
  const targets = op.targets.map((t) =>
    t.anchor === u.anchor ? { anchor: g.anchor, expect: g.piece.name } : t,
  );
  return {
    code: "group_member",
    anchor: u.anchor,
    group: g.anchor,
    options: [
      { tool: "deck.place", input: { ...wire, targets } },
      { tool: "deck.place", input: { ...wire, member: true } },
    ],
  };
}

function sharesBox(w: LookWork, op: PlaceOp, t: PlaceOp["targets"][number]): RefusalReason | null {
  const n = w.d.bound.nodeOf(t.anchor);
  if (n?.kind !== "bullet_group") return null;
  const at = n.path.slice(0, -1);
  const box = w.d.bound.anchorOf(n.slide, at.length > 1 ? "member" : "piece", at);
  const slide = w.state.deck.slides.find((s) => s.key === n.slide);
  const piece = slide === undefined ? null : pieceAt(slide.pieces, at);
  const slideAnchor = w.d.bound.anchorOf(n.slide, "slide", []);
  if (box === null || piece === null || slideAnchor === null) return null;
  const wire = placeWire(w, op);
  const b = piece.box;
  const m = op.move;
  const x = m === undefined ? b.x : "dx" in m ? b.x + m.dx : (m.x ?? b.x);
  const y = m === undefined ? b.y : "dx" in m ? b.y + m.dy : (m.y ?? b.y);
  return {
    code: "group_shares_box",
    group: t.anchor,
    box,
    others: Math.max(1, (piece.text?.paragraphs.length ?? 1) - 1),
    options: [
      { tool: "deck.place", input: { ...wire, targets: [{ anchor: box, expect: t.expect }] } },
      {
        tool: "doc.insert",
        input: {
          base: w.ctx.base,
          anchor: slideAnchor,
          where: "end",
          box: {
            x: inches(x as Emu),
            y: inches(y as Emu),
            w: inches(b.w),
            h: inches(b.h),
            like: box,
          },
          blocks: [{ text: "" }],
        },
      },
    ],
  };
}

function resolve(w: LookWork, op: PlaceOp, index: number): Item[] | RefusalReason {
  const items: Item[] = [];
  for (const t of op.targets) {
    if (items.some((i) => i.u.anchor === t.anchor)) continue;
    const shared = sharesBox(w, op, t);
    if (shared !== null) return shared;
    const r = pieceTarget(
      w,
      t,
      "a piece or a group member to place",
      "deck.bullets",
      op.member ? null : (u) => groupMember(w, op, u),
    );
    if (!r.ok) return r.reason;
    const u = r.value;
    if (u.piece.kind === "ink")
      return { code: "read_only_piece", anchor: u.anchor, why: "ink", capability: null };
    const groups = groupsOf(u.slide, u.path);
    const own = ownOf(u.piece, groups);
    if (own === null)
      return invalid(
        index,
        "targets",
        `{${u.anchor}} has no place of its own or from its layout`,
        "a piece the view prints with a box",
      );
    items.push({ u, box0: u.piece.box, placed: { own, groups }, resized: false, centred: null });
  }
  return counts(op, items, index);
}

/** A target inside another target: the group and its member, which the op cannot both place. */
function nested(items: readonly Item[], index: number): RefusalReason | null {
  for (const a of items)
    for (const b of items) {
      const inside =
        a !== b &&
        a.u.slide === b.u.slide &&
        b.u.path.length > a.u.path.length &&
        a.u.path.every((x, k) => b.u.path[k] === x);
      if (inside)
        return invalid(
          index,
          "targets",
          `{${b.u.anchor}} is inside {${a.u.anchor}}, which the op also places`,
          "the group or its member, not both",
        );
    }
  return null;
}

function counts(op: PlaceOp, items: Item[], index: number): Item[] | RefusalReason {
  const n = items.length;
  if (n === 0) return invalid(index, "targets", "empty", "one piece or more");
  const inner = nested(items, index);
  if (inner !== null) return inner;
  const several = [op.align, op.distribute, op.order, op.row].some((a) => a !== undefined);
  if (several && new Set(items.map((i) => i.u.slide.key)).size > 1)
    return invalid(
      index,
      "targets",
      "pieces of more than one slide",
      "pieces of one slide to align, distribute, restack or add to as a row",
    );
  if (op.distribute !== undefined && n < 3)
    return invalid(index, "distribute", `${n} targets`, "three targets or more");
  if (op.align?.to === "selection" && n < 2)
    return invalid(
      index,
      "align",
      "one target aligned to the selection",
      "two targets or more, or to: slide",
    );
  const acts = [op.move, op.size, op.align, op.distribute, op.order, op.row, op.copy];
  if (acts.every((a) => a === undefined))
    return invalid(
      index,
      "move",
      "nothing to do",
      "one of move, size, align, distribute, order, row or copy",
    );
  return items;
}

function boxOf(i: Item): Box {
  return forward(i.placed);
}

function bounds(boxes: readonly Box[]): Box {
  const x = Math.min(...boxes.map((b) => b.x));
  const y = Math.min(...boxes.map((b) => b.y));
  const r = Math.max(...boxes.map((b) => b.x + b.w));
  const b = Math.max(...boxes.map((q) => q.y + q.h));
  return { x: x as Emu, y: y as Emu, w: (r - x) as Emu, h: (b - y) as Emu };
}

function shift(i: Item, dx: number, dy: number): void {
  const b = boxOf(i);
  i.placed = { ...i.placed, own: placedAt(i.placed, b.x + dx, b.y + dy) };
}

function moveStep(op: PlaceOp, items: readonly Item[]): void {
  const m = op.move;
  if (m === undefined) return;
  if ("dx" in m) {
    for (const i of items) shift(i, m.dx, m.dy);
    return;
  }
  const all = bounds(items.map(boxOf));
  const dx = m.x === null ? 0 : m.x - all.x;
  const dy = m.y === null ? 0 : m.y - all.y;
  for (const i of items) shift(i, dx, dy);
}

function sizeStep(op: PlaceOp, items: readonly Item[]): RefusalReason | null {
  const s = op.size;
  if (s === undefined) return null;
  for (const i of items) {
    if (turnedOff90(i.placed))
      return { code: "unsupported_in_v1", capability: "rotated_resize", anchor: i.u.anchor };
    // A table's size is its columns' and rows': deck.table sizes them.
    if (i.u.piece.kind === "table")
      return wrongUnit(
        i.u,
        "a piece to size: a table's columns are sized by deck.table",
        "deck.table",
      );
    const b = boxOf(i);
    const ratio = b.w === 0 ? 1 : b.h / b.w;
    let width: number = s.w ?? b.w;
    let height: number = s.h ?? b.h;
    if (s.keepAspect && s.w !== null) height = width * ratio;
    else if (s.keepAspect && s.h !== null && ratio !== 0) width = height / ratio;
    i.placed = { ...i.placed, own: sizedTo(i.placed, width, height) };
    i.resized = true;
  }
  return null;
}

/** One lone picture sized with no x, no align and no distribute: centred across its content area at its height. */
function centreStep(w: LookWork, op: PlaceOp, items: readonly Item[]): void {
  const m = op.move;
  const x = m !== undefined && ("dx" in m || m.x !== null);
  const i = items[0];
  if (op.size === undefined || x || op.align !== undefined || op.distribute !== undefined) return;
  if (items.length !== 1 || i === undefined || i.u.path.length !== 1) return;
  const b = boxOf(i);
  const area = loneArea(w.state.deck, i.u.slide, i.u.path[0] ?? -1, b);
  if (area === null) return;
  i.placed = { ...i.placed, own: placedAt(i.placed, centredX(area, b.w), b.y) };
  i.centred = area;
}

function alignStep(w: LookWork, op: PlaceOp, items: readonly Item[]): void {
  const a = op.align;
  if (a === undefined) return;
  const size = w.state.deck.size;
  const ref = a.to === "slide" ? { x: 0, y: 0, w: size.cx, h: size.cy } : bounds(items.map(boxOf));
  for (const i of items) {
    const b = boxOf(i);
    const x =
      a.edge === "left"
        ? ref.x
        : a.edge === "center"
          ? ref.x + (ref.w - b.w) / 2
          : a.edge === "right"
            ? ref.x + ref.w - b.w
            : b.x;
    const y =
      a.edge === "top"
        ? ref.y
        : a.edge === "middle"
          ? ref.y + (ref.h - b.h) / 2
          : a.edge === "bottom"
            ? ref.y + ref.h - b.h
            : b.y;
    i.placed = { ...i.placed, own: placedAt(i.placed, Math.round(x), Math.round(y)) };
  }
}

/** Equal gaps between the pieces in order along the axis, the first and the last kept where they are. */
function distributeStep(op: PlaceOp, items: readonly Item[]): void {
  if (op.distribute === undefined) return;
  const h = op.distribute === "horizontal";
  const lead = (b: Box): number => (h ? b.x : b.y);
  const len = (b: Box): number => (h ? b.w : b.h);
  const sorted = [...items].sort(
    (p, q) => lead(boxOf(p)) + len(boxOf(p)) / 2 - (lead(boxOf(q)) + len(boxOf(q)) / 2),
  );
  const boxes = sorted.map(boxOf);
  const first = boxes[0];
  const last = boxes.at(-1);
  if (first === undefined || last === undefined) return;
  const span = lead(last) + len(last) - lead(first);
  const gap = (span - boxes.reduce((s, b) => s + len(b), 0)) / (boxes.length - 1);
  let at = lead(first) + len(first) + gap;
  sorted.slice(1, -1).forEach((i, k) => {
    const b = boxes[k + 1] ?? boxOf(i);
    const to = Math.round(at);
    i.placed = { ...i.placed, own: placedAt(i.placed, h ? to : b.x, h ? b.y : to) };
    at += len(b) + gap;
  });
}

export function planPlace(w: LookWork, op: PlaceOp, index: number, id: OpId): RefusalReason | null {
  const items = resolve(w, op, index);
  if (!Array.isArray(items)) return items;
  if (op.copy !== undefined) return planCopy(w, op, op.copy, items, index, id);
  for (const i of items) {
    const clash = w.d.claim(`place:${i.u.slide.key}:${i.u.path.join(".")}`, index, i.u.anchor);
    if (clash !== null) return clash;
  }
  if (op.row !== undefined) return planRow(w, op, op.row.add, items, index, id);
  moveStep(op, items);
  const sized = sizeStep(op, items);
  if (sized !== null) return sized;
  centreStep(w, op, items);
  alignStep(w, op, items);
  distributeStep(op, items);
  const moved = items.filter((i) => !sameBox(boxOf(i), i.box0) || i.resized);
  const guard = offSlide(w, moved);
  if (guard !== null) return guard;
  const restacked = op.order === undefined ? false : restack(w, op.order, items, id);
  if (typeof restacked !== "boolean") return restacked;
  if (moved.length === 0 && !restacked)
    return { code: "no_change", index, why: "already_formatted" };
  for (const i of moved) declarePlaced(w, i, id);
  const targets = new Set(items.map((i) => i.u.anchor));
  for (const i of moved) captionsFollow(w, i.u, i.box0, boxOf(i), { id, index, targets });
  return null;
}
