// A fill batch from plan to bytes: planned on the turn's base after the turn's live fills, then written as the
// turn's one update, with the facts a receipt prints. Each value is what a reader shows: a field's before and after
// as the form view prints them, a total's result as its format shows it, a script's field with the value it still
// shows. The session adds the envelope and the read-back from verifyPdfEffect.
import type { FieldModel, PdfApplied, PdfEffect, PdfReceiptNote } from "@agentic-office/contracts";
import type { AnchorId, OpId } from "@agentic-office/types";
import { noteLineOf, shownValue } from "../projection/index.ts";
import type { PdfModel } from "../read/index.ts";
import { overflowOf } from "../notes/inside.ts";
import { LEAST_SIZE, MOST_LINES } from "../notes/printed.ts";
import { ROOM_LINES } from "../notes/printed-room.ts";
import type { Unplaced } from "../notes/printed-plan.ts";
import { NOTHING_BESIDE } from "../laid/build.ts";
import { colours } from "../laid/change.ts";
import { buildNotes, type NotesBuilt, type NoteStep } from "../notes/write.ts";
import { buildUpdate, type Built, type MoreChanges } from "./build.ts";
import { fieldValue, storedOf } from "./expect.ts";
import { planFill, type FillContext, type FillPlan } from "./plan.ts";
import { asFormSets } from "./form-own.ts";
import { earlierInPreview } from "./preview.ts";
import { refused, storedText, type FillRefused, type FillStep, type Stored } from "./types.ts";

/** The receipt's facts the core knows; readBack is verifyPdfEffect's. */
export type PdfFillFacts = Pick<
  PdfApplied,
  | "fields"
  | "computed"
  | "notComputed"
  | "secondLayer"
  | "written"
  | "signatures"
  | "drawnIn"
  | "cut"
  | "resized"
  | "wrapped"
  | "widened"
  | "restored"
  | "belowPrinted"
  | "underPrint"
  | "overRules"
  | "withdrawn"
  | "replaced"
  | "folded"
  | "write"
  | "surfaces"
>;
export interface FillApplied {
  readonly ok: true;
  /** The turn's base followed by its one update. */
  readonly bytes: Uint8Array;
  readonly effect: PdfEffect;
  readonly facts: PdfFillFacts;
  readonly notes: readonly PdfReceiptNote[];
  readonly plan: FillPlan;
  readonly built: Built;
  /** The new annotation each note the turn added is, by its op. */
  readonly noted: NotesBuilt["added"];
  /** Each changed printed note placed again, and where it went. */
  readonly moved: NotesBuilt["moved"];
  /** Each stamp printed or taken out, and where it went. */
  readonly stamped: NotesBuilt["stamped"];
  /** Each answer written into, changed in or taken out of a place a page prints for it. */
  readonly answered: NotesBuilt["answered"];
}

const pageOf = (model: PdfModel, f: FieldModel): number =>
  Math.max(1, model.pages.findIndex((p) => p.key === f.widgets[0]?.page) + 1);

function shown(cx: FillContext, f: FieldModel, s: Stored): string {
  return shownValue({ ...f, value: fieldValue(s) }, cx.base.model, cx.view);
}

const labelOf = (cx: FillContext, f: FieldModel): string | null =>
  cx.view.view === "plain" ? null : f.label.text;

function fieldsOf(cx: FillContext, plan: FillPlan): PdfApplied["fields"] {
  return plan.items.map((p) => {
    const shared = p.field.xfaNode.kind === "bound" && !p.skipped ? p.field.xfaNode.shared : [];
    return {
      op: p.step.op,
      anchor: p.field.anchor,
      label: labelOf(cx, p.field),
      fullName: p.field.fullName,
      page: pageOf(cx.base.model, p.field),
      before: shown(cx, p.field, p.before),
      after: shown(cx, p.field, p.value.stored),
      stored: storedText(p.value.stored),
      repaired: p.value.repaired?.rule ?? null,
      skipped: p.skipped,
      guard: p.step.fill.expect === null ? "empty" : "expect",
      xfaShared: shared.filter((a) => plan.writes.has(a)),
    };
  });
}

/** Each surface the write proved unchanged; the notes not, where it touched or took out any. */
function surfacesOf(
  cx: FillContext,
  plan: FillPlan,
  built: Built,
  removed: boolean,
): PdfApplied["surfaces"] {
  const { model } = cx.base;
  const touched = new Set(built.changes.flatMap((c) => (c.ref === "new" ? [] : [c.ref])));
  const pages = model.pages.map((p, i) => {
    const kept = !touched.has(p.ref) && p.content.streams.every((s) => !touched.has(s));
    return kept
      ? ({ surface: { page: i + 1 }, state: "proven_unchanged", proof: "bytes_equal" } as const)
      : ({ surface: { page: i + 1 }, state: "not_proven" } as const);
  });
  const others = (model.form?.fields.length ?? 0) - plan.writes.size;
  // A note taken out leaves its object as it was: only its page's /Annots changes.
  const notes = !removed && model.notes.every((n) => !touched.has(n.ref));
  return [
    ...pages,
    {
      surface: { named: "fields", count: Math.max(0, others) },
      state: "proven_unchanged",
      proof: "values_equal",
    },
    ...(model.notes.length === 0
      ? []
      : [
          notes
            ? ({
                surface: { named: "notes", count: model.notes.length },
                state: "proven_unchanged",
                proof: "bytes_equal",
              } as const)
            : ({
                surface: { named: "notes", count: model.notes.length },
                state: "not_proven",
              } as const),
        ]),
  ];
}

/** The notes the batch sent decide the family a signature's line names; any note in the update, `annotated`. */
function factsOf(
  cx: FillContext,
  plan: FillPlan,
  built: Built,
  notes: { readonly all: number; readonly sent: number; readonly removed: boolean },
): PdfFillFacts {
  const { model } = cx.base;
  const bound = [...plan.writes.values()].filter((w) => w.field.xfaNode.kind === "bound").length;
  const earlier = earlierInPreview(cx.base, plan.writes);
  return {
    fields: fieldsOf(cx, plan),
    computed: plan.computed.map((c) => ({
      anchor: c.field.anchor,
      label: labelOf(cx, c.field),
      fullName: c.field.fullName,
      before: shown(cx, c.field, c.before),
      after: shown(cx, c.field, { k: "text", text: c.text }),
      stored: c.text,
      of: c.of,
    })),
    notComputed: plan.notComputed.map((f) => ({
      anchor: f.anchor,
      label: labelOf(cx, f),
      fullName: f.fullName,
      shown: shown(cx, f, storedOf(f)),
      reads:
        f.calc?.kind === "script"
          ? f.calc.mentions.filter((m: AnchorId) => plan.writes.has(m))
          : [],
    })),
    secondLayer: {
      state: plan.xfaOut ? "taken_out" : plan.x.read.layer.kind === "hybrid" ? "in_step" : "none",
      fields: bound,
    },
    written: { prefixBytes: cx.base.doc.bytes.length, objects: built.changes.length },
    signatures: model.signatures.map((s) => ({
      sig: s.key,
      kind: s.kind,
      signer: s.signer,
      state: "bytes_unchanged" as const,
      family: notes.sent > 0 && plan.items.length === 0 ? ("annotate" as const) : ("fill" as const),
      locks: s.lock !== null,
      annotated: notes.all > 0,
    })),
    drawnIn: built.drawnIn,
    cut: [...built.cut, ...earlier.cut],
    resized: built.resized,
    wrapped: built.wrapped,
    widened: built.widened,
    restored: built.restored,
    belowPrinted: built.belowPrinted,
    underPrint: [...built.underPrint, ...earlier.underPrint],
    overRules: [...built.overRules, ...earlier.overRules],
    withdrawn: null,
    replaced: [],
    folded: false,
    write: "appended",
    surfaces: surfacesOf(cx, plan, built, notes.removed),
  };
}

/** A change to another author's note: refused, with the call that adds a note of ours in its place instead. */
function foreignEdit(cx: FillContext, sent: readonly NoteStep[]): FillRefused | null {
  for (const [i, s] of sent.entries()) {
    if (s.note.op !== "edit_note") continue;
    const id = s.note.note;
    const n = cx.base.model.notes.find((x) => x.anchor === id);
    // A note of ours is told by its /NM, whatever name it is signed with and whoever the session works for, so our
    // own unsigned notes, reopened after a close, are not refused as another's.
    if (n === undefined || n.ours) continue;
    const line = noteLineOf(cx.base.model, n, cx.view);
    const place =
      line.field !== null
        ? { field: line.field.anchor }
        : { at: { text: line.on ?? "", page: String(line.page) } };
    const reply = {
      tool: "pdf.annotate" as const,
      input: { base: cx.call.base, items: [{ note: s.note.text, ...place }] },
    };
    return refused({ code: "foreign_note", note: n.anchor, author: n.author, reply }, i);
  }
  return null;
}

/** A mark given another colour whose look is a drawing that does not have its colour, as a picture is: refused. */
function uncoloured(cx: FillContext, sent: readonly NoteStep[]): FillRefused | null {
  for (const [i, { note }] of sent.entries()) {
    const n = note.op === "relay" && note.colour !== undefined ? cx.base.model.notes.find((x) => x.anchor === note.note) : undefined;
    if (n !== undefined && !colours(cx.base.doc, n)) return refused({ code: "unsupported_in_v1", capability: "mark_colour", anchor: n.anchor }, i);
  }
  return null;
}

/** A printed note whose text does not fit inside the place it is written in: refused with how much fits. */
function overflowing(cx: FillContext, sent: readonly NoteStep[]): FillRefused | null {
  for (const [i, s] of sent.entries()) {
    const over = overflowOf(cx.base.doc, cx.base.model, s.note);
    if (over !== null) return refused(over, i);
  }
  return null;
}

/**
 * A printed note with no place on the line it marks, or none in the room of ruled lines that holds what it marks nor
 * beside it outside another such box: refused with how much of its text has room there, named by its item in the
 * batch, else by the batch's first. It offers what keeps the whole text first: the height of the page where it has room
 * printed, as it was asked for, then the note on screen; fewer words last, only where they lose nothing the note says.
 */
function unplacedRefusal(u: Unplaced["unplaced"], sent: readonly NoteStep[]): FillRefused {
  const where = u.room
    ? `inside the box of ruled lines that holds what it marks for a printed note, even at ${LEAST_SIZE} pt on up to ${ROOM_LINES} lines, nor beside it outside another such box`
    : `level with what it marks for a printed note, even at ${LEAST_SIZE} pt on up to ${MOST_LINES} lines`;
  const i = Math.max(
    0,
    sent.findIndex((s) => s.op === u.op),
  );
  const note = sent[i]?.note;
  const ink = note?.op === "note" && note.ink !== undefined ? ` in ${note.ink}` : "";
  const spot =
    u.spot === null
      ? ""
      : `its whole text where the page has room, begun with what it is about, \`printed${ink} on page ${u.spot.page}, ${u.spot.percent}% down: ...\`; or, for a page read on screen, `;
  return refused(
    {
      code: "invalid_input",
      issues: [
        {
          path: `items[${i}].note`,
          problem: `has no room ${where}: about ${u.fits} of its ${u.of} characters fit there`,
          expected:
            `${spot}the note without printed, as an icon whose whole text opens on screen; or, only where fewer words keep every date, amount and name it gives, its text in those fewer words`,
          didYouMean: null,
        },
      ],
    },
    i,
  );
}

/**
 * A batch on the turn's base after its live fills and notes: the new bytes and their facts, or the first refusal.
 * `notes` are the turn's note ops, its live ones then the batch's; `sent` the batch's.
 */
export function fillPdf(
  cx: FillContext,
  live: readonly FillStep[],
  batch: readonly FillStep[],
  notes: { readonly all: readonly NoteStep[]; readonly sent: readonly NoteStep[] } = {
    all: [],
    sent: [],
  },
): FillApplied | FillRefused {
  let plan: FillPlan | FillRefused;
  let built: Built | FillRefused;
  let noted: FillApplied["noted"] = [];
  let moved: FillApplied["moved"] = [];
  let stamped: FillApplied["stamped"] = [];
  let answered: FillApplied["answered"] = [];
  let unplaced: Unplaced["unplaced"] | null = null;
  const more: MoreChanges | null =
    notes.all.length === 0
      ? null
      : (k, drawn) => {
          const r = buildNotes(cx.base.doc, cx.base.model, notes.all, k, drawn, { ...NOTHING_BESIDE, ...cx.beside, ...(cx.faces == null ? {} : { faces: cx.faces }) });
          if (typeof r === "string") return r;
          if ("unplaced" in r) {
            unplaced = r.unplaced;
            return "a printed note has no place on its line";
          }
          noted = r.added;
          moved = r.moved;
          stamped = r.stamped;
          answered = r.answered;
          return { changes: r.changes, notes: r.effect };
        };
  const forbidden = foreignEdit(cx, notes.sent) ?? overflowing(cx, notes.sent) ?? uncoloured(cx, notes.sent);
  // Each value starts from what the form sets its box, not what an earlier save stored to fit another (form-own.ts).
  const written = new Set([...live, ...batch].map((s) => s.fill.field));
  const sized: FillContext = {
    ...cx,
    base: { ...cx.base, model: asFormSets(cx.base.model, written) },
  };
  if (forbidden !== null) return forbidden;
  try {
    plan = planFill(sized, live, batch);
    if (!plan.ok) return plan;
    built = buildUpdate(sized.base, plan, more, cx.faces ?? null);
  } catch (error) {
    // A file the readers took may still hold what the writer cannot: the call is refused, never thrown.
    const id = `fill: ${error instanceof Error ? error.message : String(error)}`;
    return refused({ code: "core_fault", guard: "post_write_check", id });
  }
  if (unplaced !== null) return unplacedRefusal(unplaced, notes.sent);
  if (!built.ok) return built;
  return {
    ok: true,
    bytes: built.bytes,
    effect: built.effect,
    facts: factsOf(sized, plan, built, {
      all: notes.all.length,
      sent: notes.sent.length,
      removed: notes.all.some((s) => s.note.op === "remove_note"),
    }),
    notes: plan.notes,
    plan,
    built,
    noted,
    moved,
    stamped,
    answered,
  };
}
