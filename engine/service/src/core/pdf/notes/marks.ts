// Where the notes a turn adds put their marks: what each is about, its mark placed clear of the page's content and of
// the marks placed before it on its page, and how the receipt words where it went. A printed note's place is the
// save's (printed-place.ts); write.ts writes the objects at these places.
import type {
  AnchorId,
  ObjRef,
  OpId,
  PageKey,
  PdfOp,
  Rect,
  TurnStamp,
} from "@agentic-office/types";
import type { FieldModel, PdfEffect } from "@agentic-office/contracts";
import { popupsOf } from "./page-annots.ts";
import { union } from "../answer/read.ts";
import type { FieldsDrawn } from "../fill/build.ts";
import { dictOf, refOf, type ObjectDoc } from "../objects/index.ts";
import type { PageModel, PagePlace, PdfModel } from "../read/index.ts";
import { atField, atFieldEnd, besideOther } from "./field-end.ts";
import { insideLayout, type InsideLayout } from "./inside.ts";
import { levelOf, percentDown, quoted } from "./level.ts";
import {
  across,
  atPlace,
  atWords,
  besideMark,
  drawnNote,
  FOOT,
  gapTo,
  NEAR,
  nearMark,
  placeMark,
  textHalos,
  type MarkPlace,
  type MarkWhere,
} from "./place.ts";
import { ownRows, type PrintAsk, type PrintPlace } from "./printed-place.ts";
import type { PrintedLayout } from "./printed.ts";
import { sideOf, type RoomSide } from "./printed-room.ts";
import { pointRect } from "./printed-spot.ts";
import { answeredBox, replyMark } from "./reply.ts";

/**
 * The ops pdf.annotate sends: notes, the stamps printed with them (core/pdf/stamp), and the answers written into the
 * places a page prints for them (core/pdf/answer). And the marks a caller lays, changes and puts back at places it names
 * itself (core/pdf/laid).
 */
export type NoteOp = Extract<
  PdfOp,
  { readonly op: "note" | "edit_note" | "remove_note" | "reply" | "stamp" | "unstamp" | "answer" | "lay" | "relay" | "put_back" }
>;
const NOTE_OPS: ReadonlySet<PdfOp["op"]> = new Set([
  "note",
  "edit_note",
  "remove_note",
  "reply",
  "stamp",
  "unstamp",
  "answer",
  "lay",
  "relay",
  "put_back",
]);
export const isNoteOp = (o: PdfOp): o is NoteOp => NOTE_OPS.has(o.op);
/** One note op of the turn, with the stamp of the turn that sent it: its author and date. */
export interface NoteStep {
  readonly op: OpId;
  readonly note: NoteOp;
  readonly by: TurnStamp;
}
export type AddStep = NoteStep & { readonly note: Extract<NoteOp, { op: "note" }> };
export type ReplyStep = NoteStep & { readonly note: Extract<NoteOp, { op: "reply" }> };

/** A reply is about the note it answers: its icon, or another kind's box (reply.ts). */
function replyTarget(model: PdfModel, to: AnchorId): Target | null {
  const parent = model.notes.find((n) => n.anchor === to);
  const page = model.pages.find((p) => p.key === parent?.page);
  if (parent === undefined || page === undefined) return null;
  const box = answeredBox(parent.kind, parent.rect);
  return {
    page,
    target: box,
    words: [],
    about: [box],
    after: false,
    place: null,
    box: false,
    field: null,
    spot: false,
  };
}

/**
 * What a note is about, in display space: its field's first widget, a black box, or its quoted words' first line; a
 * note that marks the place after its words is about that place, a point at their end (afterPoint).
 */
function targetOf(model: PdfModel, n: AddStep["note"]): Target | null {
  const on = n.on;
  const plain = { words: [], after: false, place: null, box: false, field: null, spot: false } as const;
  if ("field" in on) {
    const field = model.form?.fields.find((x) => x.anchor === on.field);
    const w = field?.widgets[0];
    const page = model.pages.find((p) => p.key === w?.page);
    if (field === undefined || w === undefined || page === undefined) return null;
    return { ...plain, page, target: w.rect, about: [w.rect], field };
  }
  const page = model.pages.find((p) => p.key === on.page);
  if (page === undefined) return null;
  const point = on.after === true ? afterPoint(page, on.words) : null;
  if (point !== null)
    return { ...plain, page, target: point, words: on.words, about: [point], after: true };
  const place = on.place === undefined ? undefined : page.places[on.place];
  if (place !== undefined)
    return { ...plain, page, target: place.rect, about: [place.rect], place };
  const box = on.box === undefined ? undefined : page.darkBoxes[on.box]?.rect;
  const first = box ?? on.words[0] ?? pointRect(on.x, on.top);
  const about = on.words.length > 0 ? on.words : [first];
  const spot = on.spot === true;
  return { ...plain, page, target: first, words: on.words, about, box: box !== undefined, spot };
}

/**
 * The place just after quoted words, as a thin box 2 points high: between their line and the next when nothing follows
 * them on it and the next starts within twice their line's height below, else at their end on their line, so a note
 * after a page's last words or a signature line's is level with them, not with the empty page under them.
 */
function afterPoint(page: PageModel, words: readonly Rect[]): Rect | null {
  const last = words.at(-1);
  if (last === undefined) return null;
  const line =
    page.lines.find((l) => l.rect.top < last.bottom && last.top < l.rect.bottom)?.rect ?? last;
  const ends = line.x1 - last.x1 < 3;
  const near = line.bottom + 2 * (line.bottom - line.top);
  const next = page.lines
    .map((l) => l.rect)
    .filter((r) => r.top >= line.bottom - 1 && r.top <= near && r.x0 < line.x1 && line.x0 < r.x1)
    .sort((a, b) => a.top - b.top)[0];
  const y =
    !ends || next === undefined ? (line.top + line.bottom) / 2 : (line.bottom + next.top) / 2;
  return { x0: last.x1, top: y - 1, x1: last.x1 + 1, bottom: y + 1 };
}

/** What a mark covers that a reader sees: what it is about, a black box, a drawn line, another note, printed text. */
export type Touch =
  | "what it is about"
  | "a black box"
  | "a drawn line"
  | "another note"
  | "printed text";

/** Where an added note's mark went, as the receipt words it. */
export interface MarkSaid {
  readonly where: MarkWhere;
  /** Points from the mark to the nearest of what it is about. */
  readonly gap: number;
  /** The page's line the mark sits nearest. */
  readonly by: string | null;
  /** What the mark covers, read from the page after every mark is placed. */
  readonly touches: readonly Touch[];
  /** How far down its page, in percent, the mark of a note at a place of the page alone is; null for any other. */
  readonly down: number | null;
  /** The note marks the place just after its words. */
  readonly after: boolean;
  /** The author of a note already at the place an icon marks, "" for one with none: the icon sits clear of it. */
  readonly clear: string | null;
  /** A printed note written inside a place the page prints for an answer: the place's kind, size and lines. */
  readonly inside: InsideSaid | null;
  /** The other field a note's icon on a field sits nearer than its own, where its box has no end free (field-end.ts). */
  readonly beside: AnchorId | null;
  /** A printed box's row level with its first line of text, and the other rows it reaches beside (level.ts). */
  readonly level: {
    readonly row: string | null;
    /** Points across from the row's words to the box. */
    readonly across: number;
    readonly beside: readonly string[];
    /** Where it reaches beside others, how far down its page, in percent, its whole text stands beside none. */
    readonly clear: number | null;
  } | null;
  /**
   * A printed note's text size and lines, how far its first line sits below the line it marks (above: less), whether
   * it is beside its black box because the box holds another note, whether it is outside the room of ruled lines that
   * holds what it marks, which has no place for it but for about `holds` characters of it, and, inside that room,
   * whether it is under or over the words' line.
   */
  readonly printed: {
    readonly size: number;
    readonly lines: number;
    /** The characters its longest line holds: about what one line holds there at its size. */
    readonly most: number;
    readonly shift: number;
    readonly held: boolean;
    readonly outside: boolean;
    readonly holds: number | null;
    readonly side: RoomSide;
  } | null;
}
export interface InsideSaid {
  readonly kind: PagePlace["kind"];
  readonly size: number;
  readonly lines: number;
  readonly boxes: number;
}

export interface Target {
  readonly page: PageModel;
  /** What the mark is placed level with. */
  readonly target: Rect;
  /** The quoted words, which its /QuadPoints hold. */
  readonly words: readonly Rect[];
  /** What its distance is measured from: the words, the box or field, or the place after the words. */
  readonly about: readonly Rect[];
  readonly after: boolean;
  /** The place the page prints for an answer that a printed note goes inside. */
  readonly place: PagePlace | null;
  /** It is a black box, which a printed note labels and may go inside. */
  readonly box: boolean;
  /** The field it is about. */
  readonly field: FieldModel | null;
  /** It is a place of the page alone, a height of it or level with a line: the note is about nothing it stands by. */
  readonly spot: boolean;
}

/** The words' line a note is about: what it is placed level with, or the words a note marks the place after. */
export const lineOf = (t: Target): Rect => (t.after ? t.words.at(-1) : undefined) ?? t.target;

/** Where one added note goes: what it is about, its mark's place, and a printed note's layout beside or inside. */
export interface Placed {
  readonly t: Target;
  readonly place: MarkPlace;
  readonly laid: PrintedLayout | null;
  readonly inside: InsideLayout | null;
  readonly touches: readonly Touch[];
  readonly shift: number;
  readonly held: boolean;
  readonly outside: boolean;
  /** PrintPlace's holds. */
  readonly holds: number | null;
  /** PrintPlace's clearAt. */
  readonly clearAt: number | null;
  /** MarkSaid's clear. */
  readonly clear: string | null;
  /** MarkSaid's beside. */
  readonly beside: AnchorId | null;
}

/**
 * The author of a sticky note already at the place an icon marks, its words or the note it is on, with an icon's
 * square after them; "" for one with none, null when there is none. The icon goes clear of it, as of any note.
 */
function noteThere(model: PdfModel, t: Target): string | null {
  const place = {
    x0: t.target.x0,
    top: t.target.top,
    x1: t.target.x1 + FOOT,
    bottom: Math.max(t.target.bottom, t.target.top + FOOT),
  };
  const n = model.notes.find(
    (x) =>
      x.page === t.page.key && x.kind === "note" && !x.hidden && overlaps(drawnNote(x.rect), place),
  );
  return n === undefined ? null : (n.author ?? "");
}

/** A note printed inside a place the page prints for an answer: the place, and how its text is laid out there. */
export function insideOf(doc: ObjectDoc, s: AddStep | ReplyStep, t: Target): InsideLayout | null {
  if (s.note.op !== "note" || !s.note.printed || t.place === null) return null;
  const inside = insideLayout(doc, t.place, s.note.text);
  return "max" in inside ? null : inside;
}

/** An added note's mark placed clear of `taken`, the marks this update already placed on its page. */
function placeOne(
  doc: ObjectDoc,
  model: PdfModel,
  s: AddStep | ReplyStep,
  t: Target,
  printed: PrintPlace | undefined,
  taken: Rect[],
  drawn: FieldsDrawn,
): Placed {
  const none = {
    laid: null,
    inside: null,
    touches: [],
    shift: 0,
    held: false,
    outside: false,
    holds: null,
    clearAt: null,
    clear: null,
    beside: null,
  } as const;
  if (s.note.op === "reply") {
    const p = replyMark(model, t.page, t.target, taken);
    taken.push(p.box);
    return { ...none, t, place: p };
  }
  const inside = insideOf(doc, s, t);
  if (inside !== null) {
    taken.push(t.target);
    return { ...none, t, place: { page: t.page, box: t.target, where: "inside" }, inside };
  }
  // Marked words carry the note on themselves: the mark is the words' own boxes, and takes no room from other marks.
  const mark = s.note.op === "note" && "page" in s.note.on ? s.note.on.mark : undefined;
  if (mark !== undefined)
    return { ...none, t, place: { page: t.page, box: union(t.words, t.target), where: mark } };
  if (printed !== undefined)
    return {
      ...none,
      t,
      place: { page: t.page, box: printed.box, where: printed.where },
      laid: printed.laid,
      shift: printed.shift,
      held: printed.held,
      outside: printed.outside,
      holds: printed.holds,
      clearAt: printed.clearAt ?? null,
    };
  const icon = { w: FOOT, h: FOOT };
  // An icon keeps clear of the words beside it, but one that marks the place after its words sits among them.
  const avoid = t.after ? taken : [...taken, ...textHalos(t.page)];
  // At the words, or the end of their line when that is nearer them than the margin: a long line's end can lie inches
  // from words that begin the line. A note that marks the place after its words has its icon at that place.
  const at = t.after
    ? atPlace(model, t.page, t.target, t.words, icon, avoid)
    : atWords(model, t.page, t.words, icon, avoid);
  const near = [at, besideMark(model, t.page, t.target, icon, avoid)]
    .flatMap((c) => (c === null ? [] : [{ c, gap: gapTo(c.box, t.about) }]))
    .sort((a, b) => a.gap - b.gap);
  // A place a note marks has its icon there when that is free, however near a margin is. Else a place with no drawn
  // line between it and the words, such as a plan's wall, comes before any across one, the nearest of each first.
  const there = t.after ? at : null;
  const sameSide = (c: MarkPlace): boolean => !across(t.page.strokes, c.box, t.target);
  const p =
    there ??
    near.find((x) => sameSide(x.c))?.c ??
    nearMark(model, t.page, t.target, icon, avoid, NEAR, true)?.place ??
    near[0]?.c ??
    placeMark(model, t.page, t.target, icon, avoid);
  // On a field, a place that is not beside it gives way to the empty end of its own box (field-end.ts).
  const f = t.field;
  const end =
    f === null || atField(model, t.page, f, p.box)
      ? null
      : atFieldEnd(doc, model, t.page, f, drawn.get(f.anchor), avoid);
  const chosen = end ?? p;
  taken.push(chosen.box);
  const beside = f === null || end !== null ? null : besideOther(model, t.page, f, p.box);
  return { ...none, t, place: chosen, clear: noteThere(model, t), beside };
}

const overlaps = (a: Rect, b: Rect): boolean =>
  a.x0 < b.x1 && b.x0 < a.x1 && a.top < b.bottom && b.top < a.bottom;

/** What `p`'s mark covers on its page, beside `others`, the other marks placed there. */
function touchesOf(model: PdfModel, p: Placed, others: readonly Rect[]): Touch[] {
  const page = p.t.page;
  const hit = (rs: readonly Rect[]): boolean => rs.some((r) => overlaps(r, p.place.box));
  const about = p.t.words.length > 0 ? p.t.words : p.t.about;
  const boxes = page.darkBoxes.map((b) => b.rect).filter((r) => !about.includes(r));
  const notes = model.notes.filter((n) => n.page === page.key).map((n) => drawnNote(n.rect));
  const seen: [Touch, readonly Rect[]][] = [
    ["what it is about", about],
    ["a black box", boxes],
    ["a drawn line", page.strokes],
    ["another note", [...notes, ...others]],
    ["printed text", page.lines.map((l) => l.rect)],
  ];
  const out = seen.filter(([, rs]) => hit(rs)).map(([t]) => t);
  // Words a mark is about are printed text too: said once.
  return out.includes("what it is about") ? out.filter((t) => t !== "printed text") : out;
}

/** The page's line nearest a mark, its words cut at a word's end: what a reader sees the mark sit by. */
function lineBy(page: PageModel, box: Rect): string | null {
  const near = page.lines
    .filter((l) => !l.invisible && l.text.trim() !== "")
    .map((l) => ({ l, d: gapTo(l.rect, [box]) }))
    .sort((a, b) => a.d - b.d)[0]?.l.text;
  return near === undefined ? null : quoted(near);
}

/** A printed box's rows: the one level with its first line, the others it reaches beside. */
export function rowsAt(
  about: Pick<PrintAsk, "page" | "target" | "words">,
  box: Rect,
  laid: PrintedLayout,
): Pick<NonNullable<MarkSaid["level"]>, "row" | "across" | "beside"> {
  const first = box.top + laid.base - laid.size * 0.35;
  const { level, across, beside } = levelOf(about.page, box, first, ownRows(about));
  return { row: level, across, beside };
}

export const saidOf = (p: Placed): MarkSaid => ({
  where: p.place.where,
  gap: gapTo(p.place.box, p.t.about),
  by: lineBy(p.t.page, p.place.box),
  down: p.t.spot ? percentDown(p.t.page, p.place.box) : null,
  touches: p.touches,
  after: p.t.after,
  clear: p.clear,
  beside: p.beside,
  inside:
    p.inside === null || p.t.place === null
      ? null
      : {
          kind: p.t.place.kind,
          size: p.inside.size,
          lines: p.inside.kind === "text" ? p.inside.lines.length : 1,
          boxes: p.t.place.cells.length,
        },
  level: p.laid === null ? null : { ...rowsAt(p.t, p.place.box, p.laid), clear: p.clearAt },
  printed:
    p.laid === null
      ? null
      : {
          size: p.laid.size,
          lines: p.laid.lines.length,
          most: Math.max(...p.laid.lines.map((l) => l.length)),
          shift: p.shift,
          held: p.held,
          outside: p.outside,
          holds: p.holds,
          side: p.place.where === "in_room" ? sideOf(p.place.box, lineOf(p.t)) : null,
        },
});

/**
 * Where a changed printed note's box went once laid out again for its new text, as a new note's is said. `spot`: it is
 * known to be about nothing but its own place.
 */
export function movedSaid(
  model: PdfModel,
  page: PageModel,
  { target, words = [] }: Pick<PrintAsk, "target" | "words">,
  placed: PrintPlace,
  spot: boolean,
): MarkSaid {
  const t: Target = {
    page,
    target,
    words,
    about: words.length > 0 ? words : [target],
    after: false,
    place: null,
    box: false,
    field: null,
    spot,
  };
  const p: Placed = {
    t,
    place: { page, box: placed.box, where: placed.where },
    laid: placed.laid,
    inside: null,
    touches: [],
    shift: placed.shift,
    held: placed.held,
    outside: placed.outside,
    holds: placed.holds,
    clearAt: placed.clearAt ?? null,
    clear: null,
    beside: null,
  };
  return saidOf({ ...p, touches: touchesOf(model, p, []) });
}

/** An added note or reply, with what it is about. */
export interface Targeted {
  readonly s: AddStep | ReplyStep;
  readonly t: Target;
}

/**
 * What each added note and reply is about, in the order of what they are about down each page, so the order of the
 * lines that ask for them moves no mark.
 */
export function targetsOf(
  model: PdfModel,
  adds: readonly (AddStep | ReplyStep)[],
): Targeted[] | string {
  const out: { s: AddStep | ReplyStep; t: Target; page: number }[] = [];
  for (const s of adds) {
    const t = s.note.op === "reply" ? replyTarget(model, s.note.to) : targetOf(model, s.note);
    if (t === null)
      return s.note.op === "reply"
        ? `note {${s.note.to}} is not in the turn's base`
        : `op ${s.op}'s place is not on a page of the base`;
    out.push({ s, t, page: model.pages.indexOf(t.page) });
  }
  return out.sort(
    (a, b) => a.page - b.page || a.t.target.top - b.t.target.top || a.t.target.x0 - b.t.target.x0,
  );
}

/**
 * Each added note and reply placed, on the model less the notes the turn removes, whose marks no longer hold their room:
 * a printed note at the save's place for it, `printed`; the rest clear of those and of the marks placed before them on
 * their own page, so notes taken off and written again land at their boxes.
 */
export function placeAll(
  doc: ObjectDoc,
  model: PdfModel,
  targets: readonly Targeted[],
  removed: ReadonlySet<ObjRef>,
  printed: ReadonlyMap<OpId, PrintPlace>,
  drawn: FieldsDrawn,
): Map<OpId, Placed> {
  const others = { ...model, notes: model.notes.filter((n) => !removed.has(n.ref)) };
  const taken = new Map<PageKey, Rect[]>();
  for (const { s, t } of targets) {
    const p = printed.get(s.op);
    if (p !== undefined) taken.set(t.page.key, [...(taken.get(t.page.key) ?? []), p.box]);
  }
  const out = new Map<OpId, Placed>();
  for (const { s, t } of targets) {
    const own = taken.get(t.page.key) ?? [];
    taken.set(t.page.key, own);
    out.set(s.op, placeOne(doc, others, s, t, printed.get(s.op), own, drawn));
  }
  // What each mark covers, against every other mark of its page: the receipt says it in words.
  for (const [op, p] of out) {
    const rest = (taken.get(p.t.page.key) ?? []).filter((r) => r !== p.place.box);
    // A note inside its place sits within the lines that draw the place, and marked words are the mark, by design.
    const designed =
      p.inside !== null || p.place.where === "highlight" || p.place.where === "underline";
    // An icon over its field's empty end covers that box by design.
    const touches = touchesOf(others, p, rest).filter(
      (x) => p.place.where !== "end" || x !== "what it is about",
    );
    out.set(op, { ...p, touches: designed ? [] : touches });
  }
  return out;
}

/** The notes of the base the turn changes or removes, a removed note's popup with it; the last change of one wins. */
export function changedOrRemoved(
  doc: ObjectDoc,
  model: PdfModel,
  steps: readonly NoteStep[],
):
  | {
      removed: Set<ObjRef>;
      edits: Map<ObjRef, NoteStep>;
      effect: PdfEffect["notes"][number][];
    }
  | string {
  const byAnchor = new Map(model.notes.map((n) => [n.anchor, n]));
  const removed = new Set<ObjRef>();
  const edits = new Map<ObjRef, NoteStep>();
  const effect: PdfEffect["notes"][number][] = [];
  for (const s of steps) {
    if (s.note.op !== "edit_note" && s.note.op !== "remove_note") continue;
    const n = byAnchor.get(s.note.note);
    if (n === undefined) return `note {${s.note.note}} is not in the turn's base`;
    effect.push({ op: s.op, anchor: n.anchor, removed: s.note.op === "remove_note" });
    if (s.note.op === "edit_note") edits.set(n.ref, s);
    else {
      removed.add(n.ref);
      for (const popup of popupsOf(doc, model.pages.find((p) => p.key === n.page), n.ref)) removed.add(popup);
    }
  }
  return { removed, edits, effect };
}
