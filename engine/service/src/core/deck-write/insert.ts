// insert_paragraphs: new paragraphs before or after a paragraph, or at the start or end of a box, a cell or the notes,
// which also fills an empty placeholder or empty notes. A title or one-paragraph cell named where a paragraph is wanted
// is repaired to its paragraph, a slide with one content placeholder to that placeholder, and a bullet character typed
// into a level that draws one is stripped; a paragraph with `bullet: "none"` draws none, and one with the number its
// list starts with is numbered where it would draw a bullet, the number typed before its words off them (bullet-off.ts).
// With `box`, a new text box.
import type { DeckNote, Mark, RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, InsertParagraphs, MarkSpan, NewParagraph, OpId } from "@agentic-office/types";
import { markupIn } from "../ops/text.ts";
import { effectivePara, type PieceModel } from "../pml/index.ts";
import { carryRelationships } from "../deck-refs/run-rels.ts";
import { agreedLook } from "./agreed-look.ts";
import { classFor, whereOf } from "./class-look.ts";
import { bulletIndents, numberedFrom } from "./bullet-off.ts";
import { claimBody } from "./claims.ts";
import type { Slot } from "./body.ts";
import { givenAt, written } from "./marks.ts";
import { newParagraph, type LookSource } from "./newpara.ts";
import { addNotes } from "./notes.ts";
import { cutStart, withoutNumber, type Words } from "./numbering.ts";
import { levelOf, onRuns, paraText, readPara, writePara, type Item, type Para } from "./para.ts";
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
import type { DeckWork } from "./work.ts";

type Where = { readonly before: number } | { readonly after: number } | "start" | "end";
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
      return ok({ loc: u.body, unit: u, where: op.where, note: null });
    case "slide":
      return slideSide(w, u, op, index);
    case "piece":
    case "member":
    case "cell":
      return pieceSide(u, op, index);
  }
}

/** A typed bullet, which a body that draws its own would show twice; a typed number, "2. ", is the paragraph's words. */
const BULLET_CHAR = /^(?:• |- )/u;

/** Whether paragraphs at `level` of the body draw a bullet: its class says so, or a neighbour at that level does. */
function drawsBullet(w: DeckWork, loc: BodyLoc, level: number): boolean {
  const cls = classFor(w, loc, level);
  if (cls?.look.bullet !== undefined) return cls.look.bullet !== "none";
  const k = loc.body.paragraphs.findIndex((p) => p.level === level);
  return k >= 0 && effectivePara(w.state.deck, loc.slide, loc.at, k).bullet.kind !== "none";
}

function likeOf(w: DeckWork, anchor: AnchorId): Resolved<{ para: Para; part: BodyLoc["part"] }> {
  const r = unitAt(w.bound, anchor);
  if (!r.ok) return r;
  const u = r.value;
  const loc =
    u.kind === "paragraph"
      ? u.body
      : u.kind === "piece" || u.kind === "member" || u.kind === "cell"
        ? u.body
        : null;
  const p = u.kind === "paragraph" ? u.paragraph : 0;
  const model = loc?.body.paragraphs[p];
  if (loc === null || model === undefined)
    return no(wrongUnit(u, "a paragraph to copy the look of", null));
  return ok({ para: readPara(w.plan.tokens(loc.part), model.src.token), part: loc.part });
}

/** The runs and atoms of the body's paragraphs at `level`, each run with its paragraph's look on it. */
const itemsAt = (w: DeckWork, loc: BodyLoc, level: number): Item[] =>
  w.body(loc).slots.flatMap((s) =>
    s.gone !== null || levelOf(s.para) !== level ? [] : onRuns(s.para).items,
  );

/** One new paragraph's slot, or the refusal its text or level earns. */
export function madeSlot(
  w: DeckWork,
  loc: BodyLoc,
  np: NewParagraph,
  path: string,
  level: number,
  neighbour: Para | null,
  id: OpId,
  index: number,
  given: readonly Mark[] | null,
): Resolved<Slot> {
  if (!Number.isInteger(level) || level < 1 || level > 9)
    return no({ code: "level_out_of_range", anchor: loc.holder, level, max: 9 });
  const markup = markupIn(np.text, index, `${path}.text`, true, "");
  if (markup !== null) return no(markup);
  const nw = written(np.text, `${path}.text`, null);
  if (!nw.ok) return nw;
  let { text, marks }: Words = nw.value;
  const strip = BULLET_CHAR.exec(text);
  if (strip !== null && drawsBullet(w, loc, level)) {
    w.facts.notes.push({
      note: "deck_repaired",
      rule: "bullet_char_stripped",
      field: `${path}.text`,
      from: text,
      to: text.slice(strip[0].length),
      anchor: null,
    });
    ({ text, marks } = cutStart({ text, marks }, strip[0].length));
  }
  const free = loc.cell !== null || (loc.piece !== null && loc.piece.placeholder === null);
  let src: LookSource = w.ctx.classes
    ? {
        kind: "class",
        where: whereOf(loc),
        free,
        neighbour,
        agreed: free ? null : agreedLook(itemsAt(w, loc, level)),
      }
    : { kind: "copy", para: neighbour };
  let likePart: BodyLoc["part"] | null = null;
  if (np.like !== undefined) {
    const like = likeOf(w, np.like);
    if (!like.ok) return like;
    src = { kind: "like", para: like.value.para };
    likePart = like.value.part;
  }
  const made = (t: string, m: readonly MarkSpan[]): Para =>
    newParagraph(w, w.body(loc).prefix, t, m, level, src, given);
  const para = made(text, marks);
  const { deck } = w.state;
  if (np.bullet === "none") {
    const pPr = bulletIndents(deck, loc, level, para.pPr, para.pfx, true);
    return ok(slotOf(w, loc, { ...para, pPr }, likePart, id));
  }
  const list = np.bullet === undefined ? null : numberedFrom(deck, loc, level, para, np.bullet);
  if (list === null) return ok(slotOf(w, loc, para, likePart, id));
  const words = withoutNumber({ text, marks });
  return ok(slotOf(w, loc, { ...made(words.text, words.marks), pPr: list.pPr }, likePart, id));
}

function slotOf(
  w: DeckWork,
  loc: BodyLoc,
  para: Para,
  likePart: BodyLoc["part"] | null,
  id: OpId,
): Slot {
  const xml = writePara(para);
  const raw =
    likePart === null
      ? null
      : carryRelationships(
          w.state.doc,
          w.plan,
          xml,
          { part: likePart, t: w.plan.tokens(likePart) },
          { part: loc.part, t: w.plan.tokens(loc.part) },
        );
  return {
    origin: null,
    para,
    raw: raw === xml ? null : raw,
    gone: null,
    by: id,
    made: w.mint(id),
    moved: null,
  };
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
  const neighbour = neighbourOf(w, loc, where);
  // The marks its line leaves unprinted: the only bold or italic of its own a new line with no mark keeps.
  const given = givenAt(w, loc, besideAt(loc, where));
  const slots: Slot[] = [];
  const levels: number[] = [];
  for (const [j, np] of op.paragraphs.entries()) {
    const level = np.level ?? (neighbour === null ? 1 : levelOf(neighbour));
    const at = `ops[${index}].paragraphs[${j}]`;
    const s = madeSlot(w, loc, np, at, level, neighbour, id, index, given);
    if (!s.ok) return s.reason;
    slots.push(s.value);
    levels.push(level);
  }
  const fill = (where === "start" || where === "end") && w.body(loc).isEmpty();
  if (fill) fillEmpty(w, loc, id);
  w.body(loc).place(fill ? "end" : where, slots);
  recordMade(w, loc, slots, levels, id);
  return null;
}
