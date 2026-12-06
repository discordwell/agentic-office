// A PDF batch as the kernel applies it: core/pdf/fill plans the batch on the turn's base after the turn's live fills
// and writes the base followed by one update that holds them all, so the saved version adds one revision a turn. The
// draft's model is read again by the kernel's reopen; the effect guard then holds the bytes to the effect. An item
// whose value the field already holds is skipped and lands no op.
import type {
  ApplyContext,
  FormatApply,
  PdfApplied,
  PdfProposalEntry,
  PdfViewSwitches,
  RefusalReason,
} from "@agentic-office/contracts";
import type { AnchorMap, CallId, OpId, PdfAnchorEntry } from "@agentic-office/types";
import { inheritPdfAnchors, issuedBy, mintForOp, pdfEntryOf } from "../../core/anchors/index.ts";
import {
  fillPdf,
  type FillApplied,
  type FillBase,
  type FillStep,
} from "../../core/pdf/fill/index.ts";
import { foldedOurs, writtenByUs, type NoteOp, type NoteStep } from "../../core/pdf/notes/index.ts";
import { openObjects, type ObjectDoc } from "../../core/pdf/objects/index.ts";
import type { PdfModel } from "../../core/pdf/read/index.ts";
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
    return { op: n.op, entry };
  });
  const removed = notes.flatMap((s) =>
    s.note.op === "remove_note" ? [{ op: s.op, anchor: s.note.note }] : [],
  );
  return inheritPdfAnchors(base, { made, removed }, ctx.draft);
}

/** What the turn saves on a file no signature covers: what came in plus one update of ours (core/pdf/notes/history.ts). */
export const foldedOf = (base: PdfModel, doc: ObjectDoc): Promise<Uint8Array | null> =>
  foldedOurs(doc, base.signatures.length > 0);

/**
 * What the saved file keeps of notes of ours the turn changed or removed, and of field values an earlier save of ours
 * wrote that the turn replaced; no history when it touched neither.
 */
function historyOf(
  base: FillBase,
  notes: readonly NoteStep[],
  applied: FillApplied,
  folded: Uint8Array | null,
): Pick<PdfApplied, "withdrawn" | "replaced" | "folded"> {
  const ours = notes.some((s) => {
    if (s.note.op === "note" || s.note.op === "reply") return false;
    const anchor = s.note.note;
    return base.model.notes.some((n) => n.anchor === anchor && n.ours);
  });
  const fields = [...applied.plan.writes.values()].map((w) => w.field);
  const again = new Set(
    writtenByUs(
      base.doc,
      fields.map((f) => f.ref),
    ),
  );
  const replaced = fields.filter((f) => again.has(f.ref)).map((f) => f.anchor);
  const kept = base.model.signatures.length > 0 ? "kept_signed" : "kept";
  const withdrawn = !ours && replaced.length === 0 ? null : folded !== null ? "dropped" : kept;
  return { withdrawn, replaced, folded: folded !== null };
}

/** The live fills after this batch: the turn's, then each item that changed a value. */
export const liveAfter = (start: PdfDraft, applied: FillApplied): FillStep[] => [
  ...start.live,
  ...applied.plan.items.filter((p) => !p.skipped).map((p) => p.step),
];

export async function applyPdf(
  view: PdfView,
  call: PdfCall,
  ctx: ApplyContext,
  callId: CallId,
  arm: PdfViewSwitches,
): Promise<FormatApply<PdfDraft, "pdf">> {
  const base = fillBaseOf(view);
  const steps: FillStep[] = call.batch.ops.flatMap((o, k) =>
    o.op === "fill" ? [{ op: (ctx.firstOp + k) as OpId, fill: o }] : [],
  );
  const isNote = (o: (typeof call.batch.ops)[number]): o is NoteOp =>
    o.op === "note" || o.op === "edit_note" || o.op === "remove_note" || o.op === "reply";
  const sent: NoteStep[] = call.batch.ops.flatMap((o, k) =>
    isNote(o) ? [{ op: (ctx.firstOp + k) as OpId, note: o, by: ctx.stamp }] : [],
  );
  const notes = [...view.state.notes, ...sent];
  const applied = fillPdf(
    {
      base,
      view: arm,
      call: { base: call.batch.base, input: call.input },
      pdfium: view.base.pdfium,
    },
    view.state.live,
    steps,
    { all: notes, sent },
  );
  if (!applied.ok) return { ...applied, reason: repeatExplained(applied.reason, base.model) };
  const doc = await objectsOf(applied.bytes);
  if (typeof doc === "string") return fault(doc);
  const live = liveAfter(view.state, applied);
  const folded = await foldedOf(view.base.model, doc);
  const next: PdfDraft = {
    ...view.state,
    anchors: noteAnchors(view.base.anchors, notes, applied.noted, ctx),
    doc,
    origin: base,
    live,
    notes,
    effect: applied.effect,
    facts: writeFacts(view.state, applied, arm, sent, historyOf(base, notes, applied, folded)),
    folded,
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
