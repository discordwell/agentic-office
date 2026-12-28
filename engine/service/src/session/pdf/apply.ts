// A PDF batch as the kernel applies it: core/pdf/fill plans the batch on the turn's base after the turn's live fills
// and writes the base followed by one update that holds them all, so the saved version adds one revision a turn. The
// draft's model is read again by the kernel's reopen; the effect guard then holds the bytes to the effect. An item
// whose value the field already holds is skipped and lands no op.
import type {
  ApplyContext,
  FieldModel,
  FieldValue,
  FormatApply,
  PdfApplied,
  PdfProposalEntry,
  PdfViewSwitches,
  RefusalReason,
} from "@agentic-office/contracts";
import type { AnchorId, AnchorMap, CallId, OpId, PdfAnchorEntry, TurnStamp } from "@agentic-office/types";
import {
  inheritPdfAnchors,
  issuedBy,
  mintForOp,
  namedByWords,
  pdfEntryOf,
  storedNames,
} from "../../core/anchors/index.ts";
import {
  fillPdf,
  type FillApplied,
  type FillBase,
  type FillContext,
  type FillStep,
} from "../../core/pdf/fill/index.ts";
import { foldedOurs, isNoteOp, wholeOf, type NoteStep } from "../../core/pdf/notes/index.ts";
import { signerOf } from "../../core/comments/index.ts";
import { openObjects, type ObjectDoc } from "../../core/pdf/objects/index.ts";
import type { PdfModel } from "../../core/pdf/read/index.ts";
import { ONLY_WRITE } from "./pages.ts";
import { writeFacts } from "./receipt.ts";
import type { PdfCall, PdfDraft, PdfView } from "./types.ts";

const fault = (id: string): FormatApply<PdfDraft, "pdf"> => ({
  ok: false,
  reason: { code: "core_fault", guard: "post_write_check", id },
  index: null,
});

/** The turn's base of a view, as core/pdf/fill takes it. */
export const fillBaseOf = (view: { readonly base: PdfDraft }): FillBase => ({
  doc: view.base.doc,
  model: view.base.model,
});

/** The object layer of bytes the core just wrote, or why they do not read. */
export async function objectsOf(bytes: Uint8Array): Promise<ObjectDoc | string> {
  const r = await openObjects(bytes);
  return r.ok ? r.doc : `the written bytes do not read: ${r.refusal.reason}`;
}

/**
 * A field of a master page's later copy has no XFA node of its own: its refusal says it repeats the first page's
 * field, which can be filled, and names that one.
 */
function repeatExplained(reason: RefusalReason, model: PdfModel): RefusalReason {
  if (reason.code !== "xfa_unbound") return reason;
  const fields = model.form?.fields ?? [];
  const field = fields.find((f) => f.anchor === reason.fields[0]);
  const first = field?.fullName.replace(/(#pageSet\[\d+\]\.[^.[]+)\[[1-9]\d*\]/u, "$1[0]");
  const can = fields.find((f) => f.fullName === first && f.anchor !== field?.anchor);
  if (can === undefined) return reason;
  return {
    ...reason,
    why: `it is a copy of {${can.anchor}} that the form draws again on a later page, so it cannot be filled on its own: fill {${can.anchor}}, and every copy shows it`,
  };
}

/**
 * The base's anchors after the turn's notes. The reader asks an anchor of every note, so each note the turn adds gets
 * one, drawn from the proposal and its op so that a rebuild after a revert draws the same; a removed note's retires.
 */
export function noteAnchors(
  base: AnchorMap<PdfAnchorEntry>,
  notes: readonly NoteStep[],
  noted: FillApplied["noted"],
  ctx: Pick<ApplyContext, "proposal" | "draft">,
): AnchorMap<PdfAnchorEntry> {
  const issued = issuedBy(base);
  const made = noted.map((n) => {
    const anchor = mintForOp(ctx.proposal, n.op, 0, issued);
    issued.add(anchor);
    const entry = pdfEntryOf({ kind: "note", page: n.page, ref: n.ref, nm: n.nm }, anchor);
    const [name] = n.nm === null ? [] : storedNames([namedByWords("note", n.nm, "")]);
    return { op: n.op, entry: name === undefined ? entry : { ...entry, name } };
  });
  const removed = notes.flatMap((s) =>
    s.note.op === "remove_note" ? [{ op: s.op, anchor: s.note.note }] : [],
  );
  return inheritPdfAnchors(base, { made, removed }, ctx.draft);
}

/** A value a field holds, which a new one replaces: text, a ticked box, a choice, a signature. */
const holds = (v: FieldValue): boolean =>
  v.v === "text"
    ? v.text !== ""
    : v.v === "state"
      ? v.on
      : v.v === "chosen"
        ? v.exports.length > 0
        : v.v === "signed";

/**
 * Whether replacing the field's value leaves something to hide: it holds one, and not its default (/DV), the form's
 * own value, such as a placeholder's "Write here", which the saved file keeps in /DV whatever the save does.
 */
const hidden = (f: FieldModel): boolean =>
  holds(f.value) &&
  (f.defaultValue === null || JSON.stringify(f.defaultValue) !== JSON.stringify(f.value));

/**
 * The fields the turn's update gives a new value where they held one, and whether it changes or removes a note, takes
 * out a stamp, or writes over or takes out an answer written into a page.
 */
export function replacedBy(
  applied: FillApplied,
  notes: readonly NoteStep[],
): { readonly fields: AnchorId[]; readonly notes: boolean } {
  const fields = [...applied.plan.writes.values()].map((w) => w.field).filter(hidden);
  return {
    fields: fields.map((f) => f.anchor),
    notes: notes.some(
      (s) =>
        s.note.op === "edit_note" ||
        s.note.op === "remove_note" ||
        s.note.op === "relay" ||
        (s.note.op === "put_back" && s.note.note !== null) ||
        s.note.op === "unstamp" ||
        (s.note.op === "answer" && s.note.was !== null),
    ),
  };
}

/** The bytes a turn saves in place of its draft's, and how they were written. */
export interface Saved {
  readonly bytes: Uint8Array | null;
  readonly how: "appended" | "folded" | "whole";
}

/**
 * What the turn saves. On a file no signature covers, a turn that replaces or removes a value or a note writes the
 * file whole, so nothing replaced stays in it, and any other turn saves what came in plus one update of ours
 * (core/pdf/notes/history.ts). A signed file, usage rights included, keeps its revisions, which its signature covers.
 * A file that does not read back the same written whole keeps every revision too, so an earlier one holds all that
 * the turn replaced, as its receipt says, and not only what a fold would leave.
 */
export async function savedOf(base: PdfModel, doc: ObjectDoc, replaces: boolean): Promise<Saved> {
  const signed = base.signatures.length > 0;
  if (replaces && !signed) {
    const whole = await wholeOf(doc, base.formOwn);
    return whole === null ? { bytes: null, how: "appended" } : { bytes: whole, how: "whole" };
  }
  const folded = await foldedOurs(doc, signed);
  return { bytes: folded, how: folded === null ? "appended" : "folded" };
}

/**
 * What the saved file keeps of the values and notes the turn replaced or removed: nothing when written whole; every
 * earlier revision when signed or when the whole write did not read back; no history when it touched neither.
 */
function historyOf(
  signed: boolean,
  replaced: ReturnType<typeof replacedBy>,
  saved: Saved,
): Pick<PdfApplied, "withdrawn" | "replaced" | "folded" | "write"> {
  const kept = signed ? "kept_signed" : "kept";
  const withdrawn =
    !replaced.notes && replaced.fields.length === 0
      ? null
      : saved.how === "appended"
        ? kept
        : "dropped";
  return {
    withdrawn,
    replaced: replaced.fields,
    folded: saved.how === "folded",
    write: saved.how === "whole" ? "compacted" : "appended",
  };
}

/** The live fills after this batch: the turn's, then each item that changed a value. */
export const liveAfter = (start: PdfDraft, applied: FillApplied): FillStep[] => [
  ...start.live,
  ...applied.plan.items.filter((p) => !p.skipped).map((p) => p.step),
];

/** The stamp a turn's notes carry: its date, and the name its actor signs with. */
export const signedStamp = (ctx: Pick<ApplyContext, "actor" | "stamp">): TurnStamp => ({
  ...ctx.stamp,
  author: signerOf(ctx.actor),
});

export async function applyPdf(
  view: PdfView,
  call: PdfCall,
  ctx: ApplyContext,
  callId: CallId,
  arm: PdfViewSwitches,
  given: Pick<FillContext, "faces" | "beside">,
): Promise<FormatApply<PdfDraft, "pdf">> {
  if (view.state.paged !== null) return { ok: false, reason: ONLY_WRITE, index: null };
  const base = fillBaseOf(view);
  const steps: FillStep[] = call.batch.ops.flatMap((o, k) =>
    o.op === "fill" ? [{ op: (ctx.firstOp + k) as OpId, fill: o }] : [],
  );
  const sent: NoteStep[] = call.batch.ops.flatMap((o, k) =>
    isNoteOp(o) ? [{ op: (ctx.firstOp + k) as OpId, note: o, by: signedStamp(ctx) }] : [],
  );
  const notes = [...view.state.notes, ...sent];
  const applied = fillPdf(
    {
      base,
      view: arm,
      call: { base: call.batch.base, input: call.input },
      pdfium: view.base.pdfium,
      ...given,
    },
    view.state.live,
    steps,
    { all: notes, sent },
  );
  if (!applied.ok) return { ...applied, reason: repeatExplained(applied.reason, base.model) };
  const doc = await objectsOf(applied.bytes);
  if (typeof doc === "string") return fault(doc);
  const live = liveAfter(view.state, applied);
  const replaced = replacedBy(applied, notes);
  const saved = await savedOf(view.base.model, doc, replaced.notes || replaced.fields.length > 0);
  const signed = base.model.signatures.length > 0;
  const next: PdfDraft = {
    ...view.state,
    anchors: noteAnchors(view.base.anchors, notes, applied.noted, ctx),
    doc,
    origin: base,
    live,
    notes,
    effect: applied.effect,
    facts: writeFacts(view.state, applied, arm, sent, historyOf(signed, replaced, saved)),
    folded: saved.bytes,
  };
  const landed = new Set(live.map((s) => s.op));
  const entries: PdfProposalEntry[] = [
    ...steps.filter((s) => landed.has(s.op)).map((s) => ({ op: s.op, pdf: s.fill })),
    ...sent.map((s) => ({ op: s.op, pdf: s.note })),
  ]
    .sort((a, b) => a.op - b.op)
    .map((s) => ({
      op: s.op,
      call: callId,
      source: { pdf: s.pdf, base: call.batch.base },
      state: "live" as const,
    }));
  return { ok: true, next, effect: applied.effect, notes: applied.notes, entries };
}
