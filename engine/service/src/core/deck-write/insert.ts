// insert_paragraphs: new paragraphs before or after a paragraph, or at the start or end of a box, a cell or the notes,
// which also fills an empty placeholder or empty notes. A title or one-paragraph cell named where a paragraph is wanted
// is repaired to its paragraph, a slide with one content placeholder to that placeholder, and a bullet character typed
// into a level that draws one is stripped; a paragraph with `bullet: "none"` draws none, and one with the number its
// list starts with is numbered where it would draw a bullet, the number typed before its words off them (made-line.ts).
// With `box`, a new text box.
import type { DeckNote, RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, InsertParagraphs, OpId } from "@agentic-office/types";
import type { PieceModel } from "../pml/index.ts";
import { claimBody } from "./claims.ts";
import type { Slot } from "./body.ts";
import { madeSlot, type Sides } from "./made-line.ts";
import { givenAt } from "./marks.ts";
import { addNotes } from "./notes.ts";
import { levelOf, paraText, type Para } from "./para.ts";
import { wrongUnit } from "./target.ts";
import { planTextBox } from "./textbox.ts";
import {
  no,
  ok,
  paragraphAnchor,
  textAt,
  unitAt,
  type BodyLoc,
  type Resolved,
  type Unit,
} from "./units.ts";
import { cellBeside } from "./table/cell-beside.ts";
import type { DeckWork } from "./work.ts";

export type Where = { readonly before: number } | { readonly after: number } | "start" | "end";
interface Point {
  readonly loc: BodyLoc | null;
  /** A slide with no notes slide yet, when loc is null. */
  readonly unit: Unit;
  readonly where: Where;
  readonly note: DeckNote | null;
}

const repaired = (
  index: number,
  rule: "piece_to_paragraph" | "slide_to_content",
  from: string,
  to: string,
  anchor: AnchorId,
): DeckNote => ({
  note: "deck_repaired",
  rule,
  field: `ops[${index}].anchor`,
  from,
  to,
  anchor,
});

/**
 * wrong_unit for a `where` the anchor does not take: start and end want a box, notes or slide, before and after
 * a paragraph. It suggests the unit that takes it: the paragraph's box, or the notes' first or last paragraph.
 */
function wrongWhere(
  w: DeckWork,
  u: Extract<Unit, { kind: "paragraph" | "notes" }>,
  where: InsertParagraphs["where"],
): RefusalReason {
  if (u.kind === "paragraph")
    return wrongUnit(u, `a box, notes or slide, for "${where}"`, null, {
      anchor: u.body.holder,
      text: textAt(u.body, 0),
      why: "contains",
    });
  const n = u.body?.body.paragraphs.length ?? 0;
  const p = where === "before" ? 0 : n - 1;
  const a = u.body === null || n === 0 ? null : paragraphAnchor(w.bound, u.body, p);
  const s =
    a === null || u.body === null || a === u.anchor
      ? null
      : { anchor: a, text: textAt(u.body, p), why: "nearby" as const };
  return wrongUnit(u, `a paragraph of the notes, for "${where}"`, null, s);
}

const READ_ONLY = new Set<PieceModel["kind"]>(["chart", "smartart", "media", "ole", "ink"]);

function pieceSide(
  u: Extract<Unit, { kind: "piece" | "member" | "cell" }>,
  op: InsertParagraphs,
  index: number,
): Resolved<Point> {
  if (u.kind !== "cell" && (u.piece.alternate || READ_ONLY.has(u.piece.kind)))
    return no({
      code: "read_only_piece",
      anchor: u.anchor,
      why: u.piece.alternate ? "alternate_content" : (u.piece.kind as "chart"),
      capability: null,
    });
  const loc = u.body;
  if (loc === null) return no(wrongUnit(u, "a paragraph, a box, a cell or notes", null));
  if (op.where === "start" || op.where === "end")
    return ok({ loc, unit: u, where: op.where, note: null });
  if (loc.body.paragraphs.length !== 1)
    return no(wrongUnit(u, "a paragraph, for before or after; or start or end of this box", null));
  const where = op.where === "before" ? { before: 0 } : { after: 0 };
  return ok({
    loc,
    unit: u,
    where,
    note: repaired(index, "piece_to_paragraph", u.anchor, "its paragraph", u.anchor),
  });
}

function slideSide(
  w: DeckWork,
  u: Extract<Unit, { kind: "slide" }>,
  op: InsertParagraphs,
  index: number,
): Resolved<Point> {
  const content = u.slide.pieces
    .map((p, i) => ({ p, i }))
    .filter(
      ({ p }) =>
        p.placeholder !== null &&
        (p.placeholder.type === "body" || p.placeholder.type === "obj") &&
        p.text !== null,
    );
  const only = content.length === 1 ? content[0] : undefined;
  if (only === undefined)
    return no(wrongUnit(u, "a paragraph, a box or notes; or a slide with a box", "deck.slides"));
  const piece = unitAt(w.bound, w.bound.anchorOf(u.slide.key, "piece", [only.i]) ?? u.anchor);
  if (
    !piece.ok ||
    (piece.value.kind !== "piece" && piece.value.kind !== "member") ||
    piece.value.body === null
  )
    return no(wrongUnit(u, "a paragraph, a box or notes", null));
  const where = op.where === "start" ? "start" : "end";
  return ok({
    loc: piece.value.body,
    unit: piece.value,
    where,
    note: repaired(index, "slide_to_content", u.anchor, piece.value.anchor, u.anchor),
  });
}

function pointOf(w: DeckWork, op: InsertParagraphs, index: number): Resolved<Point> {
  const r = unitAt(w.bound, op.anchor);
  if (!r.ok) return r;
  const u = r.value;
  const between = op.where === "before" || op.where === "after";
  switch (u.kind) {
    case "paragraph":
      if (!between) return no(wrongWhere(w, u, op.where));
      return ok({
        loc: u.body,
        unit: u,
        where: op.where === "before" ? { before: u.paragraph } : { after: u.paragraph },
        note: null,
      });
    case "bullet_group":
      return ok({
        loc: u.body,
        unit: u,
        where:
          op.where === "before" || op.where === "start" ? { before: u.first } : { after: u.last },
        note: null,
      });
    case "notes":
      if (between) return no(wrongWhere(w, u, op.where));
      return ok({ loc: u.body, unit: u, where: op.where === "start" ? "start" : "end", note: null });
    case "slide":
      return slideSide(w, u, op, index);
    case "piece":
    case "member":
    case "cell":
      return pieceSide(u, op, index);
  }
}

/** An empty placeholder or empty notes gives up its empty lines to the text that fills it. */
export function fillEmpty(w: DeckWork, loc: BodyLoc, id: OpId): void {
  for (const s of w.body(loc).slots) {
    if (s.origin === null || s.gone !== null) continue;
    s.gone = "deleted";
    s.by = id;
    const a = paragraphAnchor(w.bound, loc, s.origin);
    if (a !== loc.holder) w.anchors.removed.push({ op: id, anchor: a });
  }
}

/** The index of the paragraph a new one lands beside. */
const besideAt = (loc: BodyLoc, where: Where): number =>
  where === "start"
    ? 0
    : where === "end"
      ? loc.body.paragraphs.length - 1
      : "before" in where
        ? where.before
        : where.after;

/** The paragraph a new one copies its level and, in a free box, its look from: the one it lands beside. */
function neighbourOf(w: DeckWork, loc: BodyLoc, where: Where): Para | null {
  const at = besideAt(loc, where);
  return w.body(loc).slots.find((s) => s.origin === at)?.para ?? null;
}

/** The body's lines on each side of `where`. */
function sidesOf(w: DeckWork, loc: BodyLoc, where: Where): Pick<Sides, "above" | "below"> {
  const slots = w.body(loc).slots.filter((s) => s.gone === null);
  const at = besideAt(loc, where) + (where === "end" || (typeof where === "object" && "after" in where) ? 1 : 0);
  const k = slots.findIndex((s) => s.origin !== null && s.origin >= at);
  const [above, below] = k < 0 ? [slots, []] : [slots.slice(0, k), slots.slice(k)];
  return { above: above.map((s) => s.para).reverse(), below: below.map((s) => s.para) };
}

/** Each new paragraph made and declared, with the level the op asked for. */
function recordMade(
  w: DeckWork,
  loc: BodyLoc,
  slots: readonly Slot[],
  levels: readonly number[],
  id: OpId,
): void {
  for (const [k, s] of slots.entries()) {
    if (s.made === null) continue;
    const label = paraText(s.para);
    w.facts.made.push({
      op: id,
      anchor: s.made,
      kind: "paragraph",
      slide: w.slideNumber(loc.slide),
      label,
      from: null,
    });
    w.declare({
      op: id,
      anchor: s.made,
      kind: "paragraph",
      text: label,
      box: null,
      level: levels[k] ?? 1,
    });
  }
}

const noParagraphs = (index: number): RefusalReason => ({
  code: "invalid_input",
  issues: [
    {
      path: `ops[${index}].paragraphs`,
      problem: "empty",
      expected: "one paragraph or more",
      didYouMean: null,
    },
  ],
});

export function planInsert(
  w: DeckWork,
  op: InsertParagraphs,
  index: number,
  id: OpId,
): RefusalReason | null {
  if (op.paragraphs.length === 0) return noParagraphs(index);
  if (op.box !== undefined) return planTextBox(w, op, index, id);
  const point = pointOf(w, op, index);
  if (!point.ok) return point.reason;
  const { loc, where, note } = point.value;
  if (note !== null) w.facts.notes.push(note);
  if (loc === null) return addNotes(w, point.value.unit, op, index, id);
  const clash = claimBody(w, loc, index, op.anchor);
  if (clash !== null) return clash;
  return insertAt(w, loc, where, op.paragraphs, index, id);
}

/** New paragraphs made at `where` in a body the op has claimed, each in the look of the one it lands beside. */
export function insertAt(
  w: DeckWork,
  loc: BodyLoc,
  where: Where,
  paragraphs: InsertParagraphs["paragraphs"],
  index: number,
  id: OpId,
): RefusalReason | null {
  const fill = (where === "start" || where === "end") && w.body(loc).isEmpty();
  const cell = fill ? cellBeside(w, loc) : null;
  const neighbour = cell?.para ?? neighbourOf(w, loc, where);
  // The marks its line leaves unprinted: the only bold or italic of its own a new line with no mark keeps.
  const given = cell === null ? givenAt(w, loc, besideAt(loc, where)) : cell.given;
  const { above, below } = sidesOf(w, loc, where);
  const slots: Slot[] = [];
  const levels: number[] = [];
  for (const [j, np] of paragraphs.entries()) {
    const level = np.level ?? (neighbour === null ? 1 : levelOf(neighbour));
    const at = `ops[${index}].paragraphs[${j}]`;
    const s = madeSlot(w, loc, np, at, level, neighbour, id, index, given, {
      above: [...slots.map((x) => x.para).reverse(), ...above],
      below,
      cell: cell !== null,
    });
    if (!s.ok) return s.reason;
    slots.push(s.value);
    levels.push(level);
  }
  if (fill) fillEmpty(w, loc, id);
  w.body(loc).place(fill ? "end" : where, slots);
  recordMade(w, loc, slots, levels, id);
  return null;
}
