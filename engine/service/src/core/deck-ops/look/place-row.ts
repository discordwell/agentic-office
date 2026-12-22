// A row added to (place `row`). The targets are pieces of one size at equal steps along one line. Each text of `add`
// becomes a copy of the last piece, a step on; every other row of the same parent at the same step, such as the lines
// between the pieces, gains as many copies of its last. The row then keeps its span: along its line a point p goes to
// L + (p - L) * s and a length l to l * s, with L the row's start and s = span / (span + k * step), for the row, the
// copies and every piece of the row's parent that lies inside the span. A picture, a table and a piece turned off a
// right angle keep their size and move by their centre. Pieces outside the span stay. With `fit` the row's words are
// made smaller together where the narrower pieces no longer hold them (row-fit.ts).
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, Box, Emu, OpId, PlaceOp } from "@agentic-office/types";
import { inches } from "@agentic-office/types";
import { unitAt } from "../../deck-write/units.ts";
import { pieceAt, type PieceModel, type SlideModel } from "../../pml/index.ts";
import {
  forward,
  groupsOf,
  ownOf,
  placedAt,
  sameBox,
  sizedTo,
  turnedOff90,
  type Own,
  type Placed,
} from "./frame.ts";
import type { Item } from "./place.ts";
import { placeGuards } from "./place-guards.ts";
import { declarePlaced } from "./place-write.ts";
import { addCopy, newTexts, uncopiable, type Copy, type NewText } from "./row-copy.ts";
import { shareRow } from "./row-fit.ts";
import { anchorAt } from "./targets.ts";
import type { LookWork } from "./work.ts";

type Axis = "x" | "y";
interface Row {
  readonly axis: Axis;
  /** The targets in order along the axis. */
  readonly items: readonly Item[];
  readonly last: Item;
  readonly step: number;
  /** The first piece's start along the axis, and the length from there to the last piece's end. */
  readonly start: number;
  readonly span: number;
}
/** Another row of the parent at the row's step, in order. */
interface Grid {
  readonly items: readonly Item[];
  readonly last: Item;
}

// Inferred: a step, a size or a span's edge placed by hand is off by up to a point.
const TOL = 12_700;
const near = (p: number, q: number): boolean => Math.abs(p - q) <= TOL;
const lead = (a: Axis, b: Box): number => (a === "x" ? b.x : b.y);
const len = (a: Axis, b: Box): number => (a === "x" ? b.w : b.h);
const across = (a: Axis, b: Box): number => (a === "x" ? b.y : b.x);
const inch = (v: number): number => inches(Math.round(v) as Emu);
const ROW = "pieces of one size at equal steps along one line";

const invalid = (
  index: number,
  field: string,
  problem: string,
  expected: string,
): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path: `ops[${index}].${field}`, problem, expected, didYouMean: null }],
});

function lineOf(boxes: readonly Box[]): Axis | null {
  const first = boxes[0];
  if (first === undefined) return null;
  if (boxes.every((b) => near(b.y, first.y))) return "x";
  return boxes.every((b) => near(b.x, first.x)) ? "y" : null;
}

/** The pieces in order along the axis, each with its start. */
function ordered(a: Axis, items: readonly Item[]): { i: Item; at: number }[] {
  return items.map((i) => ({ i, at: lead(a, forward(i.placed)) })).sort((p, q) => p.at - q.at);
}

/** The targets as a row, or the refusal that names what they are instead. */
function rowOf(items: readonly Item[], index: number): Row | RefusalReason {
  const bad = (found: string): RefusalReason => invalid(index, "targets", found, ROW);
  const boxes = items.map((i) => forward(i.placed));
  const first = boxes[0];
  if (first === undefined || items.length < 2) return bad(`${items.length} piece`);
  if (new Set(items.map((i) => i.u.path.slice(0, -1).join("."))).size > 1)
    return bad("pieces of different groups");
  const sizes = new Set(boxes.map((b) => `${inch(b.w)} × ${inch(b.h)} in`));
  if (boxes.some((b) => !near(b.w, first.w) || !near(b.h, first.h)))
    return bad(`pieces of ${sizes.size} sizes: ${[...sizes].join(", ")}`);
  const axis = lineOf(boxes);
  if (axis === null) return bad("pieces whose tops differ and whose left edges differ");
  const order = ordered(axis, items);
  const head = order[0];
  const tail = order.at(-1);
  if (head === undefined || tail === undefined) return bad(`${items.length} piece`);
  const step = (tail.at - head.at) / (order.length - 1);
  const steps = order.slice(1).map((o, k) => o.at - (order[k]?.at ?? o.at));
  if (step < TOL || steps.some((d) => !near(d, step)))
    return bad(`steps of ${steps.map(inch).join(", ")} in`);
  const span = tail.at + len(axis, first) - head.at;
  return { axis, items: order.map((o) => o.i), last: tail.i, step, start: head.at, span };
}

/** The piece at `path` as an item, or null for one the op cannot place. */
function itemAt(w: LookWork, slide: SlideModel, path: number[], p: PieceModel): Item | null {
  if (p.placeholder !== null || p.alternate || p.kind === "ink") return null;
  const anchor = anchorAt(w, slide, path);
  const r = anchor === null ? null : unitAt(w.d.bound, anchor);
  if (r === null || !r.ok) return null;
  const u = r.value;
  if (u.kind !== "piece" && u.kind !== "member") return null;
  const groups = groupsOf(slide, path);
  const own = ownOf(p, groups);
  if (own === null) return null;
  return { u, box0: p.box, placed: { own, groups }, resized: false, centred: null };
}

/** The other pieces of the row's parent that lie inside its span along its line. */
function inside(w: LookWork, row: Row): Item[] {
  const { slide, path } = row.last.u;
  const parent = path.slice(0, -1);
  const group = parent.length === 0 ? null : pieceAt(slide.pieces, parent);
  const kids = group === null ? slide.pieces : group.children;
  const targets = new Set(row.items.map((i) => i.u.path.join(".")));
  const from = row.start - TOL;
  const to = row.start + row.span + TOL;
  return kids.flatMap((p, k) => {
    const at = [...parent, k];
    const i = targets.has(at.join(".")) ? null : itemAt(w, slide, at, p);
    if (i === null) return [];
    const b = forward(i.placed);
    return lead(row.axis, b) >= from && lead(row.axis, b) + len(row.axis, b) <= to ? [i] : [];
  });
}

const alike = (a: Axis, p: Item, q: Item): boolean => {
  const b = forward(p.placed);
  const c = forward(q.placed);
  return near(b.w, c.w) && near(b.h, c.h) && near(across(a, b), across(a, c));
};

/** The set as a row at the row's step whose last piece copies whole with its text, or null. */
function gridOf(set: readonly Item[], row: Row): Grid | null {
  const order = ordered(row.axis, set);
  const even = order.every((o, k) => k === 0 || near(o.at - (order[k - 1]?.at ?? 0), row.step));
  const last = order.at(-1)?.i;
  if (!even || last === undefined || order.length < Math.max(2, row.items.length - 1)) return null;
  const p = last.u.piece;
  const whole = uncopiable(p) === null && (p.text?.paragraphs.length ?? 0) <= 1;
  return whole ? { items: order.map((o) => o.i), last } : null;
}

/** Each set of the other pieces that is itself a row at the row's step: lines between its pieces. */
function gridsOf(others: readonly Item[], row: Row): Grid[] {
  const sets: Item[][] = [];
  for (const i of others) {
    const set = sets.find((s) => s[0] !== undefined && alike(row.axis, s[0], i));
    if (set === undefined) sets.push([i]);
    else set.push(i);
  }
  return sets.flatMap((s) => gridOf(s, row) ?? []);
}

/** Copies of `src`, a step apart after it, one per text, at the size and line of `src`. */
function copiesOf(row: Row, src: Item, texts: readonly Copy["text"][]): Copy[] {
  const b = forward(src.placed);
  return texts.map((text, j) => {
    const at = lead(row.axis, b) + (j + 1) * row.step;
    const own = placedAt(src.placed, row.axis === "x" ? at : b.x, row.axis === "x" ? b.y : at);
    return { of: src, text, placed: { own, groups: src.placed.groups } };
  });
}

/** A piece's own values on the row's new scale, and whether its length changed. */
function scaled(p: Placed, kind: string, row: Row, s: number): { own: Own; resized: boolean } {
  const a = row.axis;
  const b = forward(p);
  const to = (v: number): number => row.start + (v - row.start) * s;
  const fixed = kind === "picture" || kind === "table" || turnedOff90(p);
  const length = fixed ? len(a, b) : Math.round(len(a, b) * s);
  const at = Math.round(fixed ? to(lead(a, b) + len(a, b) / 2) - length / 2 : to(lead(a, b)));
  const sized: Placed = fixed
    ? p
    : { ...p, own: sizedTo(p, a === "x" ? length : b.w, a === "x" ? b.h : length) };
  const own = placedAt(sized, a === "x" ? at : b.x, a === "x" ? b.y : at);
  return { own, resized: length !== len(a, b) };
}

/** Every piece of the row and inside its span, and every copy, on the new scale. */
function rescale(row: Row, items: readonly Item[], copies: readonly Copy[], k: number): void {
  const s = row.span / (row.span + k * row.step);
  for (const i of items) {
    const r = scaled(i.placed, i.u.piece.kind, row, s);
    i.placed = { ...i.placed, own: r.own };
    i.resized = r.resized;
  }
  for (const c of copies)
    c.placed = { ...c.placed, own: scaled(c.placed, c.of.u.piece.kind, row, s).own };
}

/** "a row of 6 now 7: …", the receipt's sentence. */
function told(row: Row, k: number, others: number, grids: readonly Grid[]): string {
  const more = grids.map(
    (g) => `, ${k} after {${g.last.u.anchor}}, the last of ${g.items.length} at the same step`,
  );
  const span = `${row.axis} ${inch(row.start)} to ${inch(row.start + row.span)} in`;
  const n = row.items.length;
  return `a row of ${n} now ${n + k}: ${k} after {${row.last.u.anchor}}${more.join("")}; it keeps ${span}, and ${others} other pieces inside it were scaled with it`;
}

function alone(op: PlaceOp, add: NonNullable<PlaceOp["row"]>["add"], index: number): RefusalReason | null {
  if ([op.move, op.size, op.align, op.distribute, op.order].some((a) => a !== undefined))
    return invalid(index, "row", "row with move, size, align, distribute or order", "row alone");
  return add.length === 0 ? invalid(index, "row.add", "empty", "one text or more") : null;
}

/** Why the row's last piece cannot take the texts, or null. */
function uncopied(row: Row, texts: readonly (readonly NewText[])[], index: number): RefusalReason | null {
  const { anchor, piece } = row.last.u;
  const why = uncopiable(piece);
  if (why !== null)
    return invalid(
      index,
      "targets",
      `{${anchor}} is ${why}`,
      "a row of shapes, text boxes, pictures or lines",
    );
  if ((piece.text?.paragraphs.length ?? 0) > 0 || texts.every((t) => t.every((p) => p.text === ""))) return null;
  return invalid(index, "row.add", `{${anchor}} holds no text`, "a row of pieces that hold text");
}

export function planRow(
  w: LookWork,
  op: PlaceOp,
  add: NonNullable<PlaceOp["row"]>["add"],
  targets: readonly Item[],
  index: number,
  id: OpId,
): RefusalReason | null {
  const refused = alone(op, add, index);
  if (refused !== null) return refused;
  const row = rowOf(targets, index);
  if ("code" in row) return row;
  const texts = newTexts(w, add, index);
  if (!Array.isArray(texts)) return texts;
  const cannot = uncopied(row, texts, index);
  if (cannot !== null) return cannot;
  const others = inside(w, row);
  for (const i of others) {
    const clash = w.d.claim(`place:${i.u.slide.key}:${i.u.path.join(".")}`, index, i.u.anchor);
    if (clash !== null) return clash;
  }
  const grids = gridsOf(others, row);
  const copies = [
    ...copiesOf(row, row.last, texts),
    ...grids.flatMap((g) =>
      copiesOf(
        row,
        g.last,
        texts.map(() => null),
      ),
    ),
  ];
  const items = [...row.items, ...others];
  rescale(row, items, copies, texts.length);
  const moved = items.filter((i) => i.resized || !sameBox(forward(i.placed), i.box0));
  const guard = placeGuards(w, items, moved);
  if (guard !== null) return guard;
  for (const i of moved) declarePlaced(w, i, id);
  shareRow(w, row.items, id);
  let prev: { of: Item; anchor: AnchorId } | null = null;
  for (const c of copies) {
    const anchor: AnchorId = prev !== null && prev.of === c.of ? prev.anchor : c.of.u.anchor;
    prev = { of: c.of, anchor: addCopy(w, c, id, { piece: c.of.u.piece, anchor }) };
  }
  const smaller = w.share < 1 ? `, their words at ${Math.round(w.share * 100)}% of their size` : "";
  w.facts.said.push(`${told(row, texts.length, others.length, grids)}${smaller}`);
  return null;
}
