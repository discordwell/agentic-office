// doc.revert and a person's newer version for a PDF: the turn's one update rebuilt from a base with the live fills
// kept, so a reverted fill leaves no byte behind, and nothing kept is the base itself. Every rebuilt draft is read
// again and held to the effect guard's six checks before it is used. A rebase pairs the person's fields with the
// base's by full name: a fill of a field the person changed is displaced with both values, and the rest are replayed
// onto the person's version, whose values win.
import type {
  ApplyContext,
  DisplacedOp,
  PdfApplied,
  PdfEngine,
  PdfProposalEntry,
  PdfViewSwitches,
  PersonChangeNote,
} from "@agentic-office/contracts";
import type { AnchorId, DraftRev, OpId, ToolActor, TurnStamp } from "@agentic-office/types";
import {
  fillPdf,
  storedOf,
  storedText,
  verifyPdfEffect,
  type FillOp,
  type FillStep,
  type PdfReaders,
} from "../../core/pdf/fill/index.ts";
import type { MachineFonts } from "../../core/pdf/print/shelf.ts";
import { isNoteOp, type NoteOp, type NoteStep } from "../../core/pdf/notes/index.ts";
import { shownValue } from "../../core/pdf/projection/index.ts";
import { noteAnchors, objectsOf, replacedBy, savedOf } from "./apply.ts";
import { reopenDraft } from "./open.ts";
import type { PdfDraft } from "./types.ts";

export interface ReplayDeps {
  readonly engine: PdfEngine;
  readonly readers: PdfReaders;
  readonly arm: PdfViewSwitches;
  readonly faces: MachineFonts | null;
}
export type Rebuilt =
  | {
      readonly ok: true;
      readonly state: PdfDraft;
      readonly readBack: PdfApplied["readBack"];
      readonly written: PdfApplied["written"];
    }
  | { readonly ok: false; readonly fault: string };

const NONE_READ = { pdfium: 0, pdfjs: 0, of: 0 } as const;

/** `kept` rebuilt as one update on `base`, read again and checked; the base itself when nothing is kept. */
export async function rebuild(
  base: PdfDraft,
  kept: readonly FillStep[],
  notes: readonly NoteStep[],
  d: ReplayDeps,
  ctx: Pick<ApplyContext, "proposal" | "draft">,
): Promise<Rebuilt> {
  const own: PdfDraft = {
    ...base,
    origin: null,
    live: [],
    notes: [],
    effect: null,
    facts: null,
    folded: null,
  };
  if (kept.length === 0 && notes.length === 0)
    return { ok: true, state: own, readBack: NONE_READ, written: null };
  const fb = { doc: base.doc, model: base.model };
  const applied = fillPdf(
    { base: fb, view: d.arm, call: { base: 0 as DraftRev, input: null }, pdfium: base.pdfium, faces: d.faces },
    kept,
    [],
    { all: notes, sent: [] },
  );
  if (!applied.ok)
    return { ok: false, fault: `the kept fills do not rebuild: ${applied.reason.code}` };
  const doc = await objectsOf(applied.bytes);
  if (typeof doc === "string") return { ok: false, fault: doc };
  const anchors = noteAnchors(base.anchors, notes, applied.noted, ctx);
  const replaces = replacedBy(applied, notes);
  const next: PdfDraft = {
    ...own,
    anchors,
    doc,
    origin: fb,
    live: kept,
    notes,
    effect: applied.effect,
    folded: (await savedOf(base.model, doc, replaces.notes || replaces.fields.length > 0)).bytes,
  };
  const reopened = await reopenDraft(next, d.engine);
  if (!reopened.ok)
    return { ok: false, fault: `the rebuilt draft does not open: ${reopened.refusal.reason}` };
  const v = await verifyPdfEffect(fb, applied.bytes, applied.effect, d.readers);
  if (v.diff !== null) return { ok: false, fault: `${v.diff.check}: ${v.diff.detail}` };
  return { ok: true, state: reopened.state, readBack: v.readBack, written: applied.facts.written };
}

const fillOf = (e: PdfProposalEntry): FillOp | null =>
  e.source.pdf.op === "fill" ? e.source.pdf : null;

/** The live fills of the proposal, but the ops named, in op order. */
export function keptSteps(
  entries: readonly PdfProposalEntry[],
  leaving: readonly OpId[],
): FillStep[] {
  return [...entries]
    .sort((a, b) => a.op - b.op)
    .flatMap((e) => {
      const fill = fillOf(e);
      return e.state === "live" && !leaving.includes(e.op) && fill !== null
        ? [{ op: e.op, fill }]
        : [];
    });
}

const noteOf = (e: PdfProposalEntry): NoteOp | null =>
  isNoteOp(e.source.pdf) ? e.source.pdf : null;

/** The live note ops but `leaving`, each with the stamp it was written under, else this turn's. */
export function keptNotes(
  entries: readonly PdfProposalEntry[],
  leaving: readonly OpId[],
  had: readonly NoteStep[],
  stamp: TurnStamp,
): NoteStep[] {
  return [...entries]
    .sort((a, b) => a.op - b.op)
    .flatMap((e) => {
      const note = noteOf(e);
      if (e.state !== "live" || leaving.includes(e.op) || note === null) return [];
      return [{ op: e.op, note, by: had.find((h) => h.op === e.op)?.by ?? stamp }];
    });
}

export const markReverted = (
  entries: readonly PdfProposalEntry[],
  reverting: readonly OpId[],
): PdfProposalEntry[] =>
  entries.map((e) =>
    reverting.includes(e.op) && e.state === "live" ? { ...e, state: "reverted" as const } : e,
  );

export interface PdfRebased {
  readonly state: PdfDraft;
  readonly entries: readonly PdfProposalEntry[];
  readonly displaced: readonly DisplacedOp[];
  readonly blocks: PersonChangeNote["blocks"];
}

/** The fields whose stored value differs between two versions, by full name. */
function changedFields(base: PdfDraft, theirs: PdfDraft): Map<string, AnchorId> {
  const was = new Map(
    (base.model.form?.fields ?? []).map((f) => [f.fullName, storedText(storedOf(f))]),
  );
  const out = new Map<string, AnchorId>();
  for (const f of theirs.model.form?.fields ?? [])
    if (was.has(f.fullName) && was.get(f.fullName) !== storedText(storedOf(f)))
      out.set(f.fullName, f.anchor);
  return out;
}

export interface RebaseInput {
  readonly base: PdfDraft;
  readonly state: PdfDraft;
  readonly entries: readonly PdfProposalEntry[];
  readonly theirs: PdfDraft;
  readonly by: ToolActor;
  readonly ctx: Pick<ApplyContext, "proposal" | "draft">;
}

/** A live note on a rebase: it names a field, a page or a note of the base, which the person's version may not keep. */
function displacedNote(e: PdfProposalEntry, note: NoteOp, by: ToolActor): DisplacedOp {
  const anchor =
    note.op === "reply"
      ? note.to
      : "note" in note
        ? (note.note ?? ("" as AnchorId))
        : "on" in note && "field" in note.on
          ? note.on.field
          : ("" as AnchorId);
  const yours = "text" in note ? (note.text ?? "") : "stamp" in note ? note.stamp.text : "";
  return { op: e.op, anchor, yours, theirs: "", actor: by };
}

/** The live fills onto the person's version: an op on a field they changed is displaced, the rest replayed. */
export async function rebasePdf(r: RebaseInput, d: ReplayDeps): Promise<PdfRebased> {
  const nameOf = new Map((r.base.model.form?.fields ?? []).map((f) => [f.anchor, f.fullName]));
  const anchorIn = new Map((r.theirs.model.form?.fields ?? []).map((f) => [f.fullName, f]));
  const mine = new Map((r.state.model.form?.fields ?? []).map((f) => [f.anchor, f]));
  const changed = changedFields(r.base, r.theirs);
  const displaced: DisplacedOp[] = [];
  const kept: FillStep[] = [];
  const entries: PdfProposalEntry[] = [];
  for (const e of r.entries) {
    const note = noteOf(e);
    // A page list was written from the file as it was: on the person's version it is displaced, never redone.
    if (e.state === "live" && e.source.pdf.op === "pages") {
      displaced.push({ op: e.op, anchor: "" as AnchorId, yours: "the page list", theirs: "", actor: r.by });
      entries.push({ ...e, state: "displaced" as const });
      continue;
    }
    if (e.state === "live" && note !== null) {
      displaced.push(displacedNote(e, note, r.by));
      entries.push({ ...e, state: "displaced" as const });
      continue;
    }
    const fill = fillOf(e);
    const target = fill === null ? undefined : anchorIn.get(nameOf.get(fill.field) ?? "");
    if (e.state !== "live" || fill === null || target === undefined) {
      entries.push(e);
      continue;
    }
    if (changed.has(target.fullName)) {
      const yours = mine.get(fill.field);
      displaced.push({
        op: e.op,
        anchor: target.anchor,
        yours: yours === undefined ? "" : shownValue(yours, r.state.model, d.arm),
        theirs: shownValue(target, r.theirs.model, d.arm),
        actor: r.by,
      });
      entries.push({ ...e, state: "displaced" as const });
      continue;
    }
    const moved: FillOp = { ...fill, field: target.anchor };
    kept.push({ op: e.op, fill: moved });
    entries.push({ ...e, source: { ...e.source, pdf: moved } });
  }
  const rebuilt = await rebuild(r.theirs, kept, [], d, r.ctx);
  const blocks: PersonChangeNote["blocks"] = [...changed.values()].flatMap((a) => {
    const f = (r.theirs.model.form?.fields ?? []).find((x) => x.anchor === a);
    return f === undefined
      ? []
      : [{ anchor: a, change: "text" as const, now: shownValue(f, r.theirs.model, d.arm) }];
  });
  if (rebuilt.ok) return { state: rebuilt.state, entries, displaced, blocks };
  // The person's version wins: what does not rebuild on it is displaced, never forced.
  const all = kept.map((s) => ({
    op: s.op,
    anchor: s.fill.field,
    yours: "",
    theirs: "",
    actor: r.by,
  }));
  return {
    state: {
      ...r.theirs,
      origin: null,
      live: [],
      notes: [],
      effect: null,
      facts: null,
      folded: null,
    },
    entries: entries.map((e) =>
      kept.some((k) => k.op === e.op) ? { ...e, state: "displaced" as const } : e,
    ),
    displaced: [...displaced, ...all],
    blocks,
  };
}
