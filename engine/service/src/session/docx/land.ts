// A Word write that passed the guard, read back from the reopened draft: the receipt's facts, the blocks the
// history records as this turn's, and what the receipts now declare of each block.
import type {
  Applied,
  ApplyContext,
  ChangedBy,
  FormatApply,
  Landing,
  OpEffect,
  ReceiptNote,
} from "@agentic-office/contracts";
import type { AnchorId, ChangeMode, DocOp, OpId } from "@agentic-office/types";
import {
  byAnchor,
  differences,
  kindOnly,
  shownStories,
  tableBlocks,
  type Difference,
  type Shown,
} from "../../core/checks/index.ts";
import { packageParts } from "../../core/opc/index.ts";
import { targetsOf } from "../../core/rebase/index.ts";
import { commentScopes, commentUnits } from "./comments.ts";
import { constructBlocks, renumberedNotes } from "./constructs.ts";
import { decidedKeys, viewContext } from "./checks.ts";
import { formatUnits } from "./format.ts";
import { renumberedItems, withNewBlocks } from "./new-blocks.ts";
import { batchFacts, changedUnits, revertAsked, surfacesOf } from "./receipt.ts";
import { notesInCallerTerms } from "./terms.ts";
import type { DocBatch, WordState, WordView } from "./types.ts";

type WordLanding = Landing<WordState, AnchorId, "docx">;
type Body = Pick<Applied, "asked" | "changed" | "revisions" | "decisions" | "surfaces">;

/**
 * Each block once, with the op that changed it last in this draft and its text in `was`, the draft before; a block
 * the draft made has none. Word's anchors do not move: no coordinates.
 */
export function historyOf(
  touched: ReadonlyMap<AnchorId, ChangedBy>,
  was: ReadonlyMap<AnchorId, Shown>,
): WordLanding["history"] {
  const changed = [...touched].map(([target, by]) => {
    const before = was.get(target)?.text;
    return before === undefined ? { target, by } : { target, by, before };
  });
  return { changed, coordinates: null };
}

/**
 * A write's notes as its mode has them: a definition made in a direct write is as direct as the rest, so it is said
 * only where it names the document's own list, and without the words on rejecting.
 */
const notesOf = (mode: ChangeMode, notes: readonly ReceiptNote[]): readonly ReceiptNote[] =>
  mode === "tracked"
    ? notes
    : notes.flatMap((n): readonly ReceiptNote[] => {
        if (n.note !== "definition_added") return [n];
        return n.own === true ? [{ ...n, direct: true }] : [];
      });

/** The receipt in its fields' order, from the kernel's envelope and the format's facts. */
function receiptOf(view: WordView, body: Body): WordLanding["receipt"] {
  return (e) => ({
    outcome: e.outcome,
    call: e.call,
    key: e.key,
    replayed: e.replayed,
    actor: e.actor,
    mode: view.mode,
    via: e.via,
    draft: e.draft,
    asked: body.asked,
    changed: body.changed,
    revisions: body.revisions,
    decisions: body.decisions,
    surfaces: body.surfaces,
    notes: notesOf(view.mode, e.notes),
    changedSinceBase: e.changedSinceBase,
    turn: e.turn,
  });
}

function opOfAnchor(
  ops: readonly DocOp[],
  firstOp: number,
  inserted: readonly { op: OpId; anchor: AnchorId }[],
): (a: AnchorId) => OpId {
  const by = new Map<AnchorId, OpId>();
  ops.forEach((op, k) => {
    for (const t of targetsOf(op)) if (!by.has(t)) by.set(t, (firstOp + k) as OpId);
  });
  for (const i of inserted) by.set(i.anchor, i.op);
  return (a) => by.get(a) ?? (firstOp as OpId);
}

/** What the receipts declare of each block the write changed, its text first, and the blocks each op created. */
function declareWrite(
  view: WordView,
  after: WordState,
  effect: OpEffect,
  diffs: readonly Difference[],
  constructs: ReturnType<typeof constructBlocks>,
): WordState {
  const declared = new Map(after.declared);
  for (const d of diffs) declared.set(d.anchor, d.after?.text ?? null);
  // A change the effect declares whose words stay is still the op's: a join whose first paragraph keeps its words
  // takes the second's properties when direct, which the scope check's compare sees (a cell's paragraph).
  const now = byAnchor(shownStories(after.doc) ?? []);
  for (const c of effect.changed)
    if (!declared.has(c.anchor)) declared.set(c.anchor, now.get(c.anchor)?.text ?? null);
  const reshaped = new Set((effect.reshaped ?? []).map((x) => x.anchor));
  for (const b of tableBlocks(after.doc, reshaped, view.stamp))
    if (!declared.has(b.anchor)) declared.set(b.anchor, b.text);
  for (const f of effect.formatted) if (!declared.has(f.anchor)) declared.set(f.anchor, f.text);
  for (const c of constructs) if (!declared.has(c.anchor)) declared.set(c.anchor, c.text);
  const created = new Map(after.created);
  for (const i of effect.inserted) created.set(i.op, [...(created.get(i.op) ?? []), i.anchor]);
  for (const c of effect.copied ?? [])
    created.set(c.op, [...(created.get(c.op) ?? []), ...c.anchors]);
  for (const m of effect.made ?? []) created.set(m.op, [...(created.get(m.op) ?? []), m.anchor]);
  return { ...after, declared, created, parts: new Set([...after.parts, ...effect.parts]) };
}

export function landWrite(
  view: WordView,
  after: WordState,
  batch: DocBatch,
  applied: FormatApply<WordState, "docx"> & { readonly ok: true },
  ctx: ApplyContext,
  marks = false,
): WordLanding {
  const { effect } = applied;
  const was = view.state.doc;
  const now = after.doc;
  const decisions = applied.entries.flatMap((e) => e.decisions ?? []);
  const facts = batchFacts(batch.batch.ops, ctx.firstOp, was, now, effect, view.actor, {
    decided: decidedKeys(decisions),
    marks,
  });
  const opOf = opOfAnchor(batch.batch.ops, ctx.firstOp, effect.inserted);
  const constructs = constructBlocks(effect, now);
  const formats = formatUnits(effect.formatted, was, now, view.actor);
  const touched = new Map<AnchorId, ChangedBy>([
    ...constructs.map((c) => [c.anchor, { kind: "your_op" as const, op: c.op }] as const),
    ...[...facts.diffs.map((d) => d.anchor), ...effect.formatted.map((f) => f.anchor)].map(
      (a) => [a, { kind: "your_op" as const, op: opOf(a) }] as const,
    ),
  ]);
  // A table format changes no block's text, so its reshaped table names the story it changed.
  const formatScopes = [
    ...formats.map((u) => u.anchor),
    ...(effect.reshaped ?? []).map((r) => r.anchor),
  ].flatMap((a) => {
    const scope = facts.scopes.get(a);
    return scope === undefined ? [] : [scope];
  });
  const surfaces = surfacesOf(was, now, facts.diffs, [
    ...commentScopes(effect.comments, now),
    ...formatScopes,
    ...constructs.map((c) => c.scope),
  ]);
  const text = facts.diffs.filter((d) => (d.after ?? d.before)?.scope !== "cmt" && !kindOnly(d));
  return {
    state: declareWrite(view, after, effect, facts.diffs, constructs),
    history: historyOf(touched, byAnchor(shownStories(was) ?? [])),
    notes: [
      ...notesInCallerTerms(applied.notes, batch.path),
      ...renumberedNotes(was, now),
      ...renumberedItems(facts.asked, was, now),
    ],
    receipt: receiptOf(view, {
      asked: withNewBlocks(facts.asked, now, viewContext(view, ctx.policy)),
      changed: [
        ...changedUnits(text, view.actor),
        ...commentUnits(effect.comments, now, view.actor, was),
        ...formats,
      ],
      revisions: effect.revisions,
      decisions,
      surfaces,
    }),
  };
}

/** A revert as op `op`: every block that differs from the draft before, from the replayed draft. */
export function landRevert(view: WordView, after: WordState, op: OpId): WordLanding {
  const was = byAnchor(shownStories(view.state.doc) ?? []);
  const diffs = differences(was, byAnchor(shownStories(after.doc) ?? []));
  const partsBefore = new Map(packageParts(view.state.doc.doc).map((p) => [p.name, p.xml?.text]));
  const parts = new Set(after.parts);
  for (const p of packageParts(after.doc.doc))
    if (partsBefore.get(p.name) !== p.xml?.text) parts.add(p.name);
  const declared = new Map(after.declared);
  for (const d of diffs) declared.set(d.anchor, d.after?.text ?? null);
  const by: ChangedBy = { kind: "your_op", op };
  return {
    state: { ...after, declared, parts },
    history: historyOf(new Map(diffs.map((d) => [d.anchor, by])), was),
    notes: [],
    receipt: receiptOf(view, {
      asked: [revertAsked(op, diffs)],
      changed: changedUnits(diffs, view.actor),
      revisions: [],
      decisions: [],
      surfaces: surfacesOf(view.state.doc, after.doc, diffs),
    }),
  };
}
