// The notes the turn's update writes: a sticky note is a /Text annotation with its popup and an icon the core draws; a
// printed note is a /FreeText annotation whose box draws its text (printed.ts); a note that marks its words is their
// /Highlight or /Underline with its popup (marked.ts). Each has as /T the session's author,
// as a Word comment does, the turn's date as /M and /CreationDate, a name of its own as /NM, the Print
// flag, and is pushed onto its page's /Annots after what is there. Its mark sits beside what it is about (marks.ts),
// a printed note where the save places it (printed-place.ts), or inside the place a page prints for an answer
// (inside.ts); what it is about stays written in it: its /NM names a field, a black box or that place, its /QuadPoints
// hold quoted words. A change writes a new version of a note with its new /Contents and /M, and a printed note's box
// drawn again; a removal takes the note and its popup out of /Annots. No other key of any object changes, and no
// field's value.
import type { PdfEffect } from "@agentic-office/contracts";
import type { NoteInk, NoteMark, ObjRef, OpId, PageKey, PdfBox, Rect } from "@agentic-office/types";
import type { FieldsDrawn } from "../fill/build.ts";
import {
  arrayOf,
  dictOf,
  nameOf,
  newRef,
  numOf,
  pdfArray,
  pdfBool,
  pdfDict,
  pdfName,
  pdfNum,
  pdfRef,
  pdfStr,
  pdfStream,
  refOf,
  withKey,
  type ObjectChange,
  type ObjectDoc,
  type PdfValue,
  PDF_NULL,
} from "../objects/index.ts";
import { latin1Bytes } from "../objects/syntax.ts";
import { at, OURS, type PageModel, type PdfModel } from "../read/index.ts";
import { textBytes } from "../fill/text-bytes.ts";
import {
  changedOrRemoved,
  movedSaid,
  placeAll,
  saidOf,
  targetsOf,
  type AddStep,
  type MarkSaid,
  type NoteStep,
  type Placed,
  type ReplyStep,
} from "./marks.ts";
import { iconAp, insertAp } from "./icons.ts";
import { insideEdit, insideLook } from "./inside.ts";
import { inkOfDa, markColour, PLAIN_INK } from "./inks.ts";
import { markAppearance, markSubtype } from "./marked.ts";
import { NOTE_AFTER, NOTE_BOX, NOTE_IN, NOTE_ON } from "./names.ts";
import { ICON } from "./place.ts";
import type { PrintPlace } from "./printed-place.ts";
import { editedOf, printedPlan, type Edited, type Unplaced } from "./printed-plan.ts";
import {
  printedDa,
  printedResources,
  printedStream,
  turnedKeys,
  type PrintedLayout,
} from "./printed.ts";
import { REPLY_AP, REPLY_BLUE } from "./reply.ts";
import { annotsChange, sharedAnnots, type Listed } from "./page-annots.ts";
import { answeredModel, planAnswers, type AnswerBuilt } from "../answer/write.ts";
import { buildPageMarks, type StampBuilt } from "../stamp/write.ts";
import { iconRect, userBox, userQuads } from "./space.ts";
import { buildLaid, laidSteps, NOTHING_BESIDE, type Beside } from "../laid/build.ts";

export type { MarkSaid, NoteOp, NoteStep } from "./marks.ts";

/** Print, NoZoom and NoRotate: the icon prints and keeps its size (ISO 32000-2 12.5.3). */
const FLAGS = 28;
/** Print: a printed note's box scales with the page. */
const PRINT = 4;

/** "2026-11-27T05:11:51.102Z" as a PDF date, D:20261127051151Z. */
export const pdfDate = (iso: string): string => `D:${iso.slice(0, 19).replace(/[-:T]/gu, "")}Z`;

/**
 * The note's own name, its /NM; on a field it names the field, on a black box the box's place among its page's boxes,
 * which the read reports the note is on.
 */
function noteName(model: PdfModel, s: NoteStep): string {
  const own = `${OURS}${s.by.date}-op${s.op}`;
  if (s.note.op !== "note") return own;
  const on = s.note.on;
  if ("box" in on && on.box !== undefined) return `${own}${NOTE_BOX}${on.box}`;
  if ("place" in on && on.place !== undefined && s.note.printed)
    return `${own}${NOTE_IN}${on.place}`;
  if ("after" in on && on.after === true) return `${own}${NOTE_AFTER}`;
  const f = "field" in on ? model.form?.fields.find((x) => x.anchor === on.field) : undefined;
  return f === undefined ? own : `${own}${NOTE_ON}${f.fullName}`;
}

interface Where {
  readonly page: PageModel;
  readonly box: PdfBox;
  readonly nm: string;
  readonly words: readonly Rect[];
  /** The icon a sticky note shows: a speech note, or a caret for a note that marks a place. */
  readonly icon?: "Comment" | "Insert";
}

const text = (t: string): PdfValue => pdfStr(textBytes(t));
const dateOf = (s: NoteStep): PdfValue => pdfStr(latin1Bytes(pdfDate(s.by.date)));
/** The note's author, /T: the session's author, as a Word comment carries it; none when that is empty. */
function signed(s: NoteStep): [string, PdfValue][] {
  const who = s.by.author.trim();
  return who === "" ? [] : [["T", text(who)]];
}
const quads = (where: Where): [string, PdfValue][] =>
  where.words.length === 0
    ? []
    : [["QuadPoints", pdfArray(userQuads(where.page, where.words).map(pdfNum))]];

/** A note's popup, closed, to the right of its mark's top right corner (x1, y1). */
const popupOf = (parent: PdfValue, x1: number, y1: number): PdfValue =>
  pdfDict([
    ["Type", pdfName("Annot")],
    ["Subtype", pdfName("Popup")],
    ["Rect", pdfArray([x1, y1 - 100, x1 + 220, y1].map(pdfNum))],
    ["Parent", parent],
    ["Open", pdfBool(false)],
    ["F", pdfNum(FLAGS)],
  ]);

/** A note on the words it is about: their highlight or underline, its text on it, with a popup (marked.ts). */
function markedObjects(
  doc: ObjectDoc,
  where: Where,
  s: AddStep,
  mark: NoteMark,
  k: number,
): ObjectChange[] {
  const [, , x1, y1] = where.box;
  const q = userQuads(where.page, where.words);
  const ink = s.note.ink ?? null;
  const annot = pdfDict([
    ["Type", pdfName("Annot")],
    ["Subtype", markSubtype(mark)],
    ["Rect", pdfArray(where.box.map(pdfNum))],
    ["QuadPoints", pdfArray(q.map(pdfNum))],
    ["Contents", text(s.note.text)],
    ...signed(s),
    ["M", dateOf(s)],
    ["CreationDate", dateOf(s)],
    ["NM", text(where.nm)],
    ["F", pdfNum(PRINT)],
    ["C", pdfArray(markColour(mark, ink).map(pdfNum))],
    ["P", pdfRef(where.page.ref)],
    ["Popup", pdfRef(newRef(doc, k + 1))],
    ["AP", pdfDict([["N", pdfRef(newRef(doc, k + 2))]])],
  ]);
  const pop = popupOf(pdfRef(newRef(doc, k)), x1, y1);
  const look = markAppearance(mark, where.box, q, markColour(mark, ink));
  return [annot, pop, look].map((value) => ({ ref: "new", value, why: "note" }));
}

/**
 * A sticky note, or with `irt` a reply to that note (/IRT, /RT /R), which a viewer that shows replies threads and one
 * that draws each note by itself shows in a reply's own look (reply.ts).
 */
function stickyObjects(
  doc: ObjectDoc,
  where: Where,
  s: NoteStep & { readonly note: { readonly text: string } },
  k: number,
  irt: ObjRef | null = null,
): ObjectChange[] {
  const self = pdfRef(newRef(doc, k));
  const [, , x1, y1] = where.box;
  const fill = markColour("icon", s.note.op === "note" ? s.note.ink : null);
  const reply: [string, PdfValue][] =
    irt === null
      ? []
      : [
          ["IRT", pdfRef(irt)],
          ["RT", pdfName("R")],
        ];
  const annot = pdfDict([
    ["Type", pdfName("Annot")],
    ["Subtype", pdfName("Text")],
    ["Rect", pdfArray(where.box.map(pdfNum))],
    ["Contents", text(s.note.text)],
    ...reply,
    ...signed(s),
    ["M", dateOf(s)],
    ["CreationDate", dateOf(s)],
    ["NM", text(where.nm)],
    ["F", pdfNum(FLAGS)],
    ["Name", pdfName(where.icon ?? "Comment")],
    ["C", pdfArray((irt === null ? fill : REPLY_BLUE).map(pdfNum))],
    ["Open", pdfBool(false)],
    ["P", pdfRef(where.page.ref)],
    ["Popup", pdfRef(newRef(doc, k + 1))],
    ["AP", pdfDict([["N", pdfRef(newRef(doc, k + 2))]])],
    ...quads(where),
  ]);
  const pop = popupOf(self, x1, y1);
  const icon = iconStream(
    irt !== null ? REPLY_AP : where.icon === "Insert" ? insertAp(fill) : iconAp(fill),
  );
  return [annot, pop, icon].map((value) => ({ ref: "new", value, why: "note" }));
}

/** A sticky note's icon drawing, in its ICON-point box. */
const iconStream = (drawn: Uint8Array): PdfValue =>
  pdfStream(
    [
      ["Type", pdfName("XObject")],
      ["Subtype", pdfName("Form")],
      ["BBox", pdfArray([0, 0, ICON, ICON].map(pdfNum))],
    ],
    drawn,
  );

const numbers = (v: PdfValue | undefined): number[] => (arrayOf(v) ?? []).map((x) => numOf(x) ?? 0);

/**
 * A mark or an icon of ours in a new ink, as what its note finds changed: its colour /C and its drawing made again,
 * the drawing the `k`th new object; null for any other note, and for a reply, whose colour says it is one.
 */
function recoloured(
  doc: ObjectDoc,
  ref: ObjRef,
  value: PdfValue,
  kind: string,
  ink: NoteInk,
  k: number,
): ObjectChange[] | null {
  const old = dictOf(value);
  if (old === null || old.has("IRT")) return null;
  let ap: PdfValue;
  let colour: readonly number[];
  if (kind === "highlight" || kind === "underline") {
    colour = markColour(kind, ink);
    ap = markAppearance(kind, numbers(old.get("Rect")), numbers(old.get("QuadPoints")), colour);
  } else if (kind === "note") {
    colour = markColour("icon", ink);
    ap = iconStream(nameOf(old.get("Name")) === "Insert" ? insertAp(colour) : iconAp(colour));
  } else return null;
  const keyed = withKey(
    withKey(value, "C", pdfArray(colour.map(pdfNum))),
    "AP",
    pdfDict([["N", pdfRef(newRef(doc, k))]]),
  );
  return [
    { ref: "new", value: ap, why: "note" },
    { ref, value: keyed, why: "edit_note" },
  ];
}

/** A printed note's text drawing, in its own space, upright as its page is shown. */
function printedAp(doc: ObjectDoc, page: PageModel, laid: PrintedLayout): PdfValue {
  return pdfStream(
    [
      ["Type", pdfName("XObject")],
      ["Subtype", pdfName("Form")],
      ["BBox", pdfArray([0, 0, laid.w, laid.h].map(pdfNum))],
      ...turnedKeys(page),
      ...printedResources(),
    ],
    latin1Bytes(printedStream(doc, laid)),
  );
}

/** A printed note's default appearance, its drawing, and its frame's keys: no border. */
interface Look {
  readonly da: string;
  readonly ap: PdfValue;
  readonly frame: readonly [string, PdfValue][];
}
const NO_BORDER: [string, PdfValue] = ["BS", pdfDict([["W", pdfNum(0)]])];
/** A printed note's text in its ink; a label inside a black box stays white, which alone reads on black. */
const inked = (laid: PrintedLayout, ink: NoteInk): PrintedLayout =>
  laid.ink === "white" ? laid : { ...laid, ink };
const printedLook = (doc: ObjectDoc, page: PageModel, laid: PrintedLayout): Look => ({
  da: printedDa(laid.size, laid.ink),
  ap: printedAp(doc, page, laid),
  frame: [NO_BORDER],
});

function printedObjects(
  doc: ObjectDoc,
  where: Where,
  s: AddStep,
  look: Look,
  k: number,
): ObjectChange[] {
  const annot = pdfDict([
    ["Type", pdfName("Annot")],
    ["Subtype", pdfName("FreeText")],
    ["Rect", pdfArray(where.box.map(pdfNum))],
    ["Contents", text(s.note.text)],
    ...signed(s),
    ["M", dateOf(s)],
    ["CreationDate", dateOf(s)],
    ["NM", text(where.nm)],
    ["F", pdfNum(PRINT)],
    ["DA", pdfStr(latin1Bytes(look.da))],
    ["Q", pdfNum(0)],
    ...look.frame,
    ["P", pdfRef(where.page.ref)],
    ["AP", pdfDict([["N", pdfRef(newRef(doc, k + 1))]])],
    ...quads(where),
  ]);
  return [
    { ref: "new", value: annot, why: "note" },
    { ref: "new", value: look.ap, why: "note" },
  ];
}

/** A mark laid where its caller says has nothing to tell of its place. */
const LAID: MarkSaid = { where: "words", gap: 0, by: null, touches: [], down: null, after: false, clear: null, inside: null, beside: null, level: null, printed: null };

export interface NotesBuilt {
  readonly changes: readonly ObjectChange[];
  readonly effect: PdfEffect["notes"];
  /**
   * The new annotation each added note is, by its op: append gives it this ref, on this page, with this /NM; and
   * where its mark went (place.ts).
   */
  readonly added: readonly ({
    readonly op: OpId;
    readonly ref: ObjRef;
    readonly page: PageKey;
    readonly nm: string;
  } & MarkSaid)[];
  /** Each changed printed note whose box was laid out and placed again, and where it went. */
  readonly moved: readonly ({ readonly op: OpId; readonly ref: ObjRef } & MarkSaid)[];
  /** Each stamp printed or taken out, and where it went (core/pdf/stamp). */
  readonly stamped: readonly StampBuilt[];
  /** Each answer written into, changed in or taken out of a place a page prints for it (core/pdf/answer). */
  readonly answered: readonly AnswerBuilt[];
}

/**
 * One placed note's or reply's objects, from the `k`th new object of the update; a reply is in reply to the note it
 * answers.
 */
function objectsOf(
  doc: ObjectDoc,
  model: PdfModel,
  s: AddStep | ReplyStep,
  p: Placed,
  nm: string,
  k: number,
): ObjectChange[] {
  const { page, words } = p.t;
  const b = p.place.box;
  const at = { page, box: userBox(page, b), nm, words };
  if (p.inside !== null && p.t.place !== null && s.note.op === "note")
    return printedObjects(
      doc,
      at,
      { ...s, note: s.note },
      { da: printedDa(p.inside.size), ...insideLook(doc, page, p.t.place, p.inside) },
      k,
    );
  if (p.laid !== null && s.note.op === "note") {
    const laid = inked(p.laid, s.note.ink ?? PLAIN_INK);
    return printedObjects(doc, at, { ...s, note: s.note }, printedLook(doc, page, laid), k);
  }
  const mark = s.note.op === "note" && "page" in s.note.on ? s.note.on.mark : undefined;
  if (mark !== undefined && s.note.op === "note")
    return markedObjects(doc, at, { ...s, note: s.note }, mark, k);
  const icon = { ...b, x1: b.x0 + ICON, bottom: b.top + ICON };
  const after = s.note.op === "note" && "after" in s.note.on && s.note.on.after === true;
  const where: Where = {
    page,
    box: iconRect(page, icon),
    nm,
    words,
    icon: after ? "Insert" : "Comment",
  };
  const to = s.note.op === "reply" ? s.note.to : null;
  const parent = model.notes.find((n) => n.anchor === to)?.ref ?? null;
  return stickyObjects(doc, where, s, k, parent);
}

/**
 * A changed note: its new text and date; a printed one's box laid out and placed again for the new text, at `printed`,
 * with where it went.
 */
function editOne(
  doc: ObjectDoc,
  model: PdfModel,
  ref: ObjRef,
  s: NoteStep,
  k: number,
  printed: { readonly e: Edited; readonly p: PrintPlace } | undefined,
): { readonly changes: ObjectChange[]; readonly said: MarkSaid | null } {
  const old = doc.get(ref);
  if (old === null || s.note.op !== "edit_note") return { changes: [], said: null };
  const value = withKey(withKey(old, "Contents", text(s.note.text)), "M", dateOf(s));
  const n = model.notes.find((x) => x.ref === ref);
  const page = model.pages.find((p) => p.key === n?.page);
  const ink = s.note.ink;
  const recolour =
    ink === undefined || n === undefined ? null : recoloured(doc, ref, value, n.kind, ink, k);
  if (recolour !== null) return { changes: recolour, said: null };
  if (n?.kind !== "free_text" || page === undefined)
    return { changes: [{ ref, value, why: "edit_note" }], said: null };
  const inside = insideEdit(doc, { page, note: n, ref, value, text: s.note.text }, k);
  if (inside !== null) return { changes: inside, said: null };
  if (printed === undefined) return { changes: [{ ref, value, why: "edit_note" }], said: null };
  const { e, p } = printed;
  // A changed note keeps the ink it was printed in, unless its line names another.
  const da = dictOf(old)?.get("DA");
  const was = inkOfDa(da?.t === "str" ? new TextDecoder("latin1").decode(da.v) : "");
  const look = printedLook(doc, page, inked(p.laid, ink ?? was ?? PLAIN_INK));
  const keyed: [string, PdfValue][] = [
    ["Rect", pdfArray(userBox(page, p.box).map(pdfNum))],
    ["AP", pdfDict([["N", pdfRef(newRef(doc, k))]])],
    ["DA", pdfStr(latin1Bytes(look.da))],
    ...look.frame,
  ];
  const redrawn = keyed.reduce((v, [key, x]) => withKey(v, key, x), value);
  const changes: ObjectChange[] = [
    { ref: "new", value: look.ap, why: "note" },
    { ref, value: redrawn, why: "edit_note" },
  ];
  const others = { ...model, notes: model.notes.filter((x) => x.ref !== ref) };
  return { changes, said: movedSaid(others, page, e.ask, p, e.spot) };
}

/**
 * The turn's notes on its base, the first of their new objects being the `k`th new object of the update. A change or a
 * removal names a note the base holds; the last change of a note wins, and a removal over a change. The notes keep
 * clear of the answers the turn writes, and its stamps of both. A printed note the save cannot place on the line it
 * marks stops the build, named with how much of its text would fit.
 */
export function buildNotes(
  doc: ObjectDoc,
  model: PdfModel,
  steps: readonly NoteStep[],
  k: number,
  drawn: FieldsDrawn = new Map(),
  beside: Beside = NOTHING_BESIDE,
): NotesBuilt | Unplaced | string {
  const taken = changedOrRemoved(doc, model, steps);
  if (typeof taken === "string") return taken;
  const { removed, edits, effect } = taken;
  const answers = planAnswers(doc, model, steps);
  if (typeof answers === "string") return answers;
  const shown = answeredModel(model, answers);
  const changes: ObjectChange[] = [];
  const added: NotesBuilt["added"][number][] = [];
  const addedOn = new Map<PageKey, Listed[]>();
  // The new notes, then the replies: each reply's objects follow every new note's.
  const adds: (AddStep | ReplyStep)[] = [
    ...steps.flatMap((s) => (s.note.op === "note" ? [{ ...s, note: s.note }] : [])),
    ...steps.flatMap((s) => (s.note.op === "reply" ? [{ ...s, note: s.note }] : [])),
  ];
  const targets = targetsOf(shown, adds);
  if (typeof targets === "string") return targets;
  const edited = [...edits]
    .filter(([ref]) => !removed.has(ref))
    .flatMap(([ref, s]) => editedOf(shown, ref, s) ?? []);
  const gone = new Set([...removed, ...edited.map((e) => e.ref)]);
  const plan = printedPlan(doc, shown, targets, edited, gone);
  if ("unplaced" in plan) return plan;
  const placed = placeAll(doc, shown, targets, removed, plan.added, drawn);
  const held = new Map<PageKey, Rect[]>();
  const hold = (key: PageKey, box: Rect): void => {
    held.set(key, [...(held.get(key) ?? []), box]);
  };
  for (const p of placed.values()) hold(p.t.page.key, p.place.box);
  for (const e of edited) {
    const p = plan.edited.get(e.ref);
    if (p !== undefined) hold(e.ask.page.key, p.box);
  }
  for (const s of adds) {
    const p = placed.get(s.op);
    if (p === undefined) return `op ${s.op} was not placed`;
    const at0 = k + changes.filter((c) => c.ref === "new").length;
    const nm = noteName(model, s);
    changes.push(...objectsOf(doc, model, s, p, nm, at0));
    const page = p.t.page.key;
    added.push({ op: s.op, ref: newRef(doc, at0), page, nm, ...saidOf(p) });
    // A sticky note's popup is listed after it; a printed note has none.
    const printed = p.laid !== null || p.inside !== null;
    const listed = (printed ? [at0] : [at0, at0 + 1]).map((i) => ({ value: pdfRef(newRef(doc, i)) }));
    addedOn.set(page, [...(addedOn.get(page) ?? []), ...listed]);
  }
  const moved: NotesBuilt["moved"][number][] = [];
  for (const [ref, s] of edits) {
    if (removed.has(ref)) continue;
    const e = edited.find((x) => x.ref === ref);
    const p = plan.edited.get(ref);
    const at0 = k + changes.filter((c) => c.ref === "new").length;
    const one = editOne(
      doc,
      model,
      ref,
      s,
      at0,
      e === undefined || p === undefined ? undefined : { e, p },
    );
    changes.push(...one.changes);
    if (one.said !== null) moved.push({ op: s.op, ref, ...one.said });
  }
  const laid = buildLaid(doc, model, laidSteps(steps), k + changes.filter((c) => c.ref === "new").length, beside);
  if (typeof laid === "string") return laid;
  changes.push(...laid.changes);
  added.push(...laid.added.map((a) => ({ ...LAID, ...a, nm: a.nm ?? "" })));
  for (const [page, refs] of laid.listed) addedOn.set(page, [...(addedOn.get(page) ?? []), ...refs]);
  const [out, shared] = [new Set([...removed, ...laid.left]), sharedAnnots(doc, model.pages)];
  for (const page of model.pages) {
    const c = annotsChange(doc, page, out, addedOn.get(page.key) ?? [], shared);
    if (c !== null) changes.push(c);
  }
  // Nothing of a removed note stays for what else names it, as the structure of a tagged file does.
  for (const ref of removed) if (doc.get(ref) !== null) changes.push({ ref, value: PDF_NULL, why: "remove_note" });
  const marks = buildPageMarks(doc, model, steps, k, { changes, answers, notes: held });
  if (typeof marks === "string") return marks;
  const { stamped, answered } = marks;
  return { changes: marks.changes, effect, added, moved, stamped, answered };
}
