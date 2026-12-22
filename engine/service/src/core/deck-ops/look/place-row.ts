// A row added to (place `row`). The targets are pieces of one size at equal steps along one line. Each text of `add`
// becomes a copy of the last piece, a step on, or of the one `after` names for it, right after that one, the pieces
// past it a step on (row-slots.ts); every other row of the same parent at the same step, such as the lines between the
// pieces, gains as many copies of its own, with the words `beside` gives them (row-beside.ts). The row then keeps its
// span: it is drawn in along its line with the copies and every piece of the row's parent that lies inside the span
// (row-scale.ts). Pieces outside the span stay. With `fit` the row's words are made smaller together where the
// narrower pieces no longer hold them (row-fit.ts).
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, Box, Emu, OpId, PlaceOp } from "@agentic-office/types";
import { inches } from "@agentic-office/types";
import { unitAt } from "../../deck-write/units.ts";
import { pieceAt, type SlideModel } from "../../pml/index.ts";
import type { PieceModel } from "../../pml/index.ts";
import { forward, groupsOf, ownOf, placedAt, sameBox } from "./frame.ts";
import type { Item } from "./place.ts";
import { placeGuards } from "./place-guards.ts";
import { declarePlaced } from "./place-write.ts";
import { besides, ordered, type Beside } from "./row-beside.ts";
import { addCopy, newTexts, uncopiable, type Copy } from "./row-copy.ts";
import { shareRow } from "./row-fit.ts";
import { drawnIn, keeps, spanOf, type Lying, type Scale } from "./row-scale.ts";
import { copiesAt, lead, len, makesRoom, near, slotsOf, TOL } from "./row-slots.ts";
import type { Axis, Room, Slots, Stand } from "./row-slots.ts";
import { anchorAt } from "./targets.ts";
import type { LookWork } from "./work.ts";

type RowAdd = NonNullable<PlaceOp["row"]>;
interface Row {
  readonly axis: Axis;
  /** The targets in order along the axis. */
  readonly order: readonly Stand[];
  readonly last: Item;
  readonly step: number;
  /** The first piece's start along the axis, and the length from there to the last piece's end. */
  readonly start: number;
  readonly span: number;
}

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
  return { axis, order, last: tail.i, step, start: head.at, span };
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
  const targets = new Set(row.order.map((o) => o.i.u.path.join(".")));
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

/** A copy of `i` that starts at `at` along the row's line, at the size and line of `i`; one of no words stays so. */
function copyAt(a: Axis, { i, at }: Stand, words: Copy["text"]): Copy {
  const none = (i.u.piece.text?.paragraphs.length ?? 0) === 0 && (words ?? []).every((x) => x.text === "");
  const text = none ? null : words;
  const b = forward(i.placed);
  const own = placedAt(i.placed, a === "x" ? at : b.x, a === "x" ? b.y : at);
  return { of: i, text, placed: { own, groups: i.placed.groups } };
}

/** The room each piece of the row, of the rows beside it and inside its span makes for the new ones. */
function roomOf(row: Row, others: readonly Item[], slots: Slots, rows: readonly Beside[]): Map<Item, Room> {
  const out = new Map<Item, Room>();
  for (const i of others) {
    const { at, length } = spanOf(row.axis, i.placed);
    const kept = keeps(i.u.piece.kind, i.placed);
    out.set(i, kept ? makesRoom(slots, at + length / 2, 0) : makesRoom(slots, at, length));
  }
  for (const g of [{ order: row.order, slots }, ...rows])
    for (const o of g.order) out.set(o.i, makesRoom(g.slots, o.at, 0));
  return out;
}

/** The row's scale with `k` more pieces: dots, pieces as wide as high, keep their size where a gap stays between them. */
function scaleOf(row: Row, k: number): Scale {
  const b = forward(row.last.placed);
  const dot = near(b.w, b.h) ? b.w : 0;
  const share = (row.span - dot) / (row.span - dot + k * row.step);
  const step = row.step * share;
  if (dot > 0 && step >= dot * 1.05) return { axis: row.axis, start: row.start + dot / 2, share, step, dots: true };
  const all = row.span / (row.span + k * row.step);
  return { axis: row.axis, start: row.start, share: all, step: row.step * all, dots: false };
}

/** Every piece of the row and inside its span, and every copy, on the new scale. */
function rescale(row: Row, room: ReadonlyMap<Item, Room>, copies: readonly Copy[], k: number): void {
  const own = new Set(row.order.map((o) => o.i));
  const standing = [...room].map(([i, r]): Lying => {
    const { at, length } = spanOf(row.axis, i.placed);
    return { placed: i.placed, kind: i.u.piece.kind, own: own.has(i), at: at + r.by, length: length + r.longer };
  });
  const made = copies.map((c): Lying => ({
    ...{ placed: c.placed, kind: c.of.u.piece.kind, own: own.has(c.of) },
    ...spanOf(row.axis, c.placed),
  }));
  const out = drawnIn(scaleOf(row, k), [...standing, ...made]);
  [...room.keys()].forEach((i, n) => {
    const to = out[n];
    if (to === undefined) return;
    i.placed = { ...i.placed, own: to.own };
    i.resized = to.resized;
  });
  copies.forEach((c, n) => {
    c.placed = { ...c.placed, own: out[room.size + n]?.own ?? c.placed.own };
  });
}

/** "a row of 6 now 7: …", the receipt's sentence. */
function told(row: Row, own: readonly Copy[], others: number, rows: readonly Beside[]): string {
  const after = [...new Set(own.map((c) => c.of))].map(
    (of) => `${own.filter((c) => c.of === of).length} after {${of.u.anchor}}`,
  );
  const [k, n] = [own.length, row.order.length];
  const more = rows.map((g) => `, ${k} beside {${g.order.at(-1)?.i.u.anchor ?? ""}}, the last of ${g.order.length} at the same step`);
  const span = `${row.axis} ${inch(row.start)} to ${inch(row.start + row.span)} in`;
  return `a row of ${n} now ${n + k}: ${after.join(", ")}${more.join("")}; it keeps ${span}, and ${others} other pieces inside it were scaled with it`;
}

function alone(op: PlaceOp, add: RowAdd["add"], index: number): RefusalReason | null {
  if ([op.move, op.size, op.align, op.distribute, op.order].some((a) => a !== undefined))
    return invalid(index, "row", "row with move, size, align, distribute or order", "row alone");
  return add.length === 0 ? invalid(index, "row.add", "empty", "one text or more") : null;
}

/** How many of the row's pieces stand before each new one, or the refusal of an `after` that breaks the row's order. */
function placesOf(row: Row, add: RowAdd, index: number): number[] | RefusalReason {
  const at = (a: AnchorId): number => row.order.findIndex((o) => o.i.u.anchor === a) + 1;
  const out = add.add.map((_, j) => {
    const a = add.after?.[j];
    return a === undefined ? row.order.length : at(a);
  });
  const wrong = out.findIndex((n, j) => n === 0 || n < (out[j - 1] ?? 0));
  if (wrong < 0) return out;
  const a = add.after?.[wrong] ?? "";
  return invalid(index, `row.after[${wrong}]`, `{${a}} is not one of the targets, in their order`, "a target for each text, in the row's order");
}

/** Why a piece of the row cannot take the text of its copy, or null. */
function uncopied(copies: readonly Copy[], index: number): RefusalReason | null {
  for (const { of, text } of copies) {
    const { anchor, piece } = of.u;
    const why = uncopiable(piece);
    if (why !== null)
      return invalid(index, "targets", `{${anchor}} is ${why}`, "a row of shapes, text boxes, pictures or lines");
    if ((piece.text?.paragraphs.length ?? 0) === 0 && (text ?? []).some((p) => p.text !== ""))
      return invalid(index, "row.add", `{${anchor}} holds no text`, "a row of pieces that hold text");
  }
  return null;
}

/** The rows beside the row, with the words `add.beside` gives their new pieces. */
function rowsBeside(w: LookWork, row: Row, add: RowAdd, others: readonly Item[], slots: Slots, index: number) {
  const given = [];
  for (const b of add.beside ?? []) {
    const texts = newTexts(w, b.add, index);
    if (!Array.isArray(texts)) return texts;
    if (b.after.length !== slots.holes.length || texts.length !== slots.holes.length)
      return invalid(index, "row.beside", `${texts.length} texts after ${b.after.length} pieces`, "as many as `add` has");
    given.push({ after: b.after, texts });
  }
  return besides(others, { axis: row.axis, step: row.step, count: row.order.length, slots }, given, index);
}

export function planRow(
  w: LookWork,
  op: PlaceOp,
  add: RowAdd,
  targets: readonly Item[],
  index: number,
  id: OpId,
): RefusalReason | null {
  const refused = alone(op, add.add, index);
  if (refused !== null) return refused;
  const row = rowOf(targets, index);
  if ("code" in row) return row;
  const texts = newTexts(w, add.add, index);
  if (!Array.isArray(texts)) return texts;
  const places = placesOf(row, add, index);
  if (!Array.isArray(places)) return places;
  const slots = slotsOf(row.order, row.step, places);
  const own = copiesAt(slots, row.order).map((c, j) => copyAt(row.axis, c, texts[j] ?? null));
  const cannot = uncopied(own, index);
  if (cannot !== null) return cannot;
  const others = inside(w, row);
  for (const i of others) {
    const clash = w.d.claim(`place:${i.u.slide.key}:${i.u.path.join(".")}`, index, i.u.anchor);
    if (clash !== null) return clash;
  }
  const rows = rowsBeside(w, row, add, others, slots, index);
  if (!Array.isArray(rows)) return rows;
  const beside = rows.flatMap((g) =>
    copiesAt(g.slots, g.order).map((c, j) => copyAt(row.axis, c, g.texts?.[j] ?? null)),
  );
  const copies = [...own, ...beside];
  rescale(row, roomOf(row, others, slots, rows), copies, texts.length);
  const moved = [...row.order.map((o) => o.i), ...others].filter((i) => i.resized || !sameBox(forward(i.placed), i.box0));
  const guard = placeGuards(w, moved);
  if (guard !== null) return guard;
  for (const i of moved) declarePlaced(w, i, id);
  shareRow(w, row.order.map((o) => o.i), id);
  let prev: { of: Item; anchor: AnchorId } | null = null;
  for (const c of copies) {
    const anchor: AnchorId = prev !== null && prev.of === c.of ? prev.anchor : c.of.u.anchor;
    prev = { of: c.of, anchor: addCopy(w, c, id, { piece: c.of.u.piece, anchor }) };
  }
  const smaller = w.share < 1 ? `, their words at ${Math.round(w.share * 100)}% of their size` : "";
  w.facts.said.push(`${told(row, own, others.length, rows)}${smaller}`);
  return null;
}
