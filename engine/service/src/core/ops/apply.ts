// applyOps: a batch on a draft, all or none. Tracked mode writes every change as a revision under the turn's
// stamp; direct mode writes the same revisions and accepts them, so one code path writes both modes.
import type {
  ApplyContext,
  ApplyOutcome,
  DocState,
  OpBatch,
  OpEffect,
  FoldKind,
  OpenDocument,
  ReceiptNote,
  RefusalReason,
  ReviewDecision,
} from "@agentic-office/contracts";
import { atOnce, type Steps } from "@agentic-office/contracts/turns";
import type { AnchorId, OpId, PartName, RevisionKey } from "@agentic-office/types";
import { AnchorMapMismatch, bindAnchors, type BoundDoc } from "../anchors/bind.ts";
import { inheritAnchors, type StoryParts } from "../anchors/inherit.ts";
import { referencesKept } from "../comments/kept-ref.ts";
import { listedUnder, takenThreads } from "../comments/threads.ts";
import { dataDecided } from "../fields/decided.ts";
import { staysOnAccept } from "../comments/visible.ts";
import { rangesShown } from "../comments/widen.ts";
import { packagePart, packageParts, replaceParts, withoutLostLinks } from "../opc/index.ts";
import { deletedNotes, noteAt } from "../projection/flatten.ts";
import type { DocView, ViewBlock } from "../projection/model.ts";
import { applyParts } from "../projection/policy.ts";
import { viewOf, viewSteps } from "../projection/view.ts";
import { revisionsOf } from "../revisions/registry/index.ts";
import { acceptSteps } from "../revisions/write/index.ts";
import { withoutLostNotes } from "../revisions/write/notes.ts";
import { allPieces, documentSteps, idsInOrder, readDocument, type WDoc } from "../wml/index.ts";
import { withEmptiedLooks } from "./emptied-look.ts";
import { foreignTaken } from "./foreign-kept.ts";
import { withMoveCut } from "./own-moves.ts";
import { planBatch, type Numbered, type Plan } from "./plan.ts";
import { withDirections } from "./directions.ts";
import { NO_EFFECT, refsSteps, withRefsDecided } from "./refs.ts";
import { applyReviews } from "./review.ts";
import { writePlans } from "./write.ts";

export interface NumberedOutcome {
  readonly outcome: ApplyOutcome;
  /** The revisions each operation wrote, in tracked mode; empty lists in direct mode. */
  readonly perOp: ReadonlyMap<OpId, readonly RevisionKey[]>;
  /** What each review_revisions operation decided. */
  readonly decisions: ReadonlyMap<OpId, readonly ReviewDecision[]>;
}

const fault = (id: string): RefusalReason => ({
  code: "core_fault",
  guard: "post_write_check",
  id,
});
const refused = (reason: RefusalReason, index: number | null): NumberedOutcome => ({
  outcome: { ok: false, reason, index },
  perOp: new Map(),
  decisions: new Map(),
});

/**
 * The notes with each thread_moved note of a comment whose reference no deletion holds in the written file marked
 * `stays`: Accept of the deletion leaves it on the kept words (comments/visible.ts staysOnAccept).
 */
function staying(
  notes: ReceiptNote[],
  plans: readonly Plan[],
  effect: OpEffect,
  doc: OpenDocument,
): ReceiptNote[] {
  const moved = plans.flatMap((p) =>
    p.k === "add" && p.notes.some((n) => n.note === "thread_moved") ? [p] : [],
  );
  if (moved.length === 0) return notes;
  const stays = staysOnAccept(readDocument(doc));
  const stay = new Set(
    moved.flatMap((p) =>
      effect.comments.some((c) => c.op === p.op && stays.has(c.id)) ? p.notes : [],
    ),
  );
  return notes.map((n) => (n.note === "thread_moved" && stay.has(n) ? { ...n, stays: true } : n));
}

function notesOf(plans: readonly Plan[]): ReceiptNote[] {
  const out: ReceiptNote[] = [];
  for (const p of plans) {
    if (p.k === "delete" || p.k === "tablefmt") out.push(...(p.notes ?? []));
    if (p.k === "tablefmt") continue;
    if (p.k === "delete" || p.k === "rows" || p.k === "columns") continue;
    // A style's first use is said once a batch: each paragraph the batch gives it notes every one (first-use.ts).
    for (const n of p.notes) {
      const said = (o: ReceiptNote): boolean =>
        o.note === "style_first_use" && n.note === "style_first_use" && o.style === n.style;
      if (!out.some(said)) out.push(n);
    }
    if (p.k === "replace" && p.folds.length > 0) {
      const kinds: FoldKind[] = [...new Set(p.folds.map((f) => f.kind))];
      out.push({ note: "folded", count: p.folds.length, kinds });
    }
  }
  return out;
}

const headerOrFooter = (s: { readonly scope: string }): boolean =>
  s.scope.startsWith("hdr") || s.scope.startsWith("ftr");

/** Each header and footer story's part before a write and its scope after it, which can renumber (inherit.ts). */
function storyParts(before: DocView, after: OpenDocument): StoryParts {
  return {
    before: new Map(before.stories.filter(headerOrFooter).map((s) => [s.scope, s.part])),
    after: new Map(
      viewOf(after)
        .stories.filter(headerOrFooter)
        .map((s) => [s.part, s.scope]),
    ),
  };
}

/** The state binds: every block it shows has one anchor. A write that breaks that is a core fault. */
function binds(state: DocState): boolean {
  try {
    bindAnchors(viewOf(state.doc), state.anchors);
    return true;
  } catch (error) {
    if (error instanceof AnchorMapMismatch) return false;
    throw error;
  }
}

/** The token a view block's source starts at. */
function tokenOf(b: ViewBlock): number {
  const s = b.source;
  switch (s.k) {
    case "p":
    case "object":
    case "sect":
      return s.para.at;
    case "tbl":
      return s.table.at;
    case "row":
      return s.cell?.at ?? s.row.at;
    case "sdt":
      return s.sdt.at;
  }
}

/**
 * The blocks of each note whose last live reference the write deleted, which the line leaves out until Accept takes
 * the note (projection/flatten.ts, deletedNotes), and of each in `lost`, which is gone from the file: each declared
 * deleted by the op that wrote the reference's block.
 */
function takenNotes(bound: BoundDoc, doc: OpenDocument, effect: OpEffect, lost: ReadonlySet<string>): OpEffect["deleted"] {
  const before = deletedNotes(bound.view.wdoc);
  const going = new Set([...lost, ...[...deletedNotes(readDocument(doc))].filter((k) => !before.has(k))]);
  if (going.size === 0) return [];
  const opOf = new Map([...effect.changed, ...effect.deleted].map((e) => [e.anchor, e.op]));
  const by = new Map<string, OpId>();
  for (const s of bound.stories)
    s.story.blocks.forEach((b, i) => {
      const op = opOf.get(s.anchors[i] ?? ("" as AnchorId));
      if (b.source.k !== "p" || op === undefined) return;
      for (const p of allPieces([b.source.para]))
        if (p.k === "object" && p.note !== null && !p.note.own)
          by.set(`${p.note.kind}:${p.note.id}`, op);
    });
  const first = effect.changed[0]?.op ?? effect.deleted[0]?.op;
  return bound.stories.flatMap((s) => {
    const story = bound.view.wdoc.stories.find((x) => x.scope === s.story.scope);
    if (story === undefined || (story.scope !== "fn" && story.scope !== "en")) return [];
    return s.story.blocks.flatMap((b, i) => {
      const key = noteAt(story, tokenOf(b)) ?? "";
      const op = by.get(key) ?? first;
      const anchor = s.anchors[i];
      if (!going.has(key) || op === undefined || anchor === undefined) return [];
      return [{ op, anchor, text: b.body.k === "text" ? b.body.text : "" }];
    });
  });
}

/**
 * `doc` with the ids of each kind of note a note came to, left or moved in since `was` in reference order, as Word saves
 * them (wml/note-parts.ts idsInOrder), and the parts that changes; null when the parts no longer read. A note goes when an
 * acceptance takes it, so a tracked deletion moves no id. Ids change in place, so every anchor stays.
 */
function notesInOrder(
  was: WDoc,
  doc: OpenDocument,
): { readonly doc: OpenDocument; readonly parts: PartName[] } | null {
  const edits = idsInOrder(was, readDocument(doc));
  if (edits.length === 0) return { doc, parts: [] };
  const r = replaceParts(doc, edits);
  return r.ok ? { doc: r.doc, parts: edits.map((e) => e.part) } : null;
}

/** The comment blocks of `tracked` whose comment the acceptance took with its last marker (notes.ts commentPass). */
function takenComments(tracked: DocState, accepted: DocState, op: OpId): OpEffect["deleted"] {
  const now = readDocument(accepted.doc).comments;
  const bound = bindAnchors(viewOf(tracked.doc), tracked.anchors);
  const goes = new Set<number>();
  for (const c of bound.view.wdoc.comments.values())
    if (!now.has(c.id)) for (const p of c.blocks) goes.add(p.at);
  if (goes.size === 0) return [];
  return bound.stories.flatMap((s) =>
    s.story.blocks.flatMap((b, i) => {
      const anchor = s.anchors[i];
      if (b.scope !== "cmt" || b.source.k !== "p" || !goes.has(b.source.para.at)) return [];
      return anchor === undefined
        ? []
        : [{ op, anchor, text: b.body.k === "text" ? b.body.text : "" }];
    }),
  );
}

/** The parts the acceptance itself rewrote, as its passes remove a note or a comment. */
function rewritten(
  tracked: DocState,
  accepted: DocState,
  written: readonly PartName[],
): PartName[] {
  return packageParts(accepted.doc)
    .filter((p) => !written.includes(p.name) && p.xml !== null)
    .filter((p) => packagePart(tracked.doc, p.name)?.xml?.text !== p.xml?.text)
    .map((p) => p.name);
}

/** A batch of review_revisions ops, which go in a call of their own: their decisions, as a write's outcome. */
function reviewed(
  base: DocState,
  ops: readonly Numbered[],
  ctx: ApplyContext,
): NumberedOutcome | null {
  const reviews = ops.flatMap((o) =>
    o.op.op === "review_revisions" ? [{ op: o.op, id: o.id }] : [],
  );
  if (reviews.length === 0) return null;
  const at = ops.findIndex((o) => o.op.op !== "review_revisions");
  if (at >= 0)
    return refused(
      {
        code: "invalid_input",
        issues: [
          {
            path: `ops[${at}].op`,
            problem: "reviews go in a call of their own",
            expected: "review_revisions ops only, or edits without them",
            didYouMean: null,
          },
        ],
      },
      at,
    );
  const r = applyReviews(base, reviews, ctx);
  if (!r.ok) return refused(r.reason, r.index);
  if (!binds(r.next)) return refused(fault("the reviewed draft and its anchors differ"), null);
  const accepted = [...r.decisions.values()].flat().flatMap((d) => (d.choice === "accept" ? [d.key] : []));
  const refs = withRefsDecided(base, r.next, accepted, ctx, reviews[0]?.id ?? ctx.firstOp, r.effect);
  if (refs === null) return refused(fault("the cross-references' part no longer reads"), null);
  if (!binds(refs.state)) return refused(fault("the reviewed draft's references and its anchors differ"), null);
  const notes = [...takenThreads(base, r.next, false), ...refs.notes];
  const out: NumberedOutcome = {
    outcome: { ok: true, next: refs.state, effect: refs.effect, notes },
    perOp: new Map(reviews.map((o) => [o.id, []])),
    decisions: withNumbers(r.decisions, r.next, refs.state),
  };
  return withPart(out, dataDecided(base.doc, refs.state.doc));
}

/** The decisions with the pending changes of a reference's number that went with them, as it has its old one again. */
function withNumbers(decisions: ReadonlyMap<OpId, readonly ReviewDecision[]>, decided: DocState, counted: DocState): Map<OpId, readonly ReviewDecision[]> {
  const out = new Map(decisions);
  const [first] = [...out].find(([, some]) => some.length > 0) ?? [];
  if (first === undefined || decided.doc === counted.doc) return out;
  const left = revisionsOf(counted.doc).byKey;
  const went = revisionsOf(decided.doc).entries.flatMap((e) => (left.has(e.key) ? [] : [e.key]));
  if (went.length > 0) out.set(first, (out.get(first) ?? []).map((d, k) => (k === 0 ? { ...d, with: [...d.with, ...went] } : d)));
  return out;
}

/** `out` with the addresses of the links the batch took away or gave another gone from the file (opc/link-rels.ts). */
function tidied(base: DocState, out: NumberedOutcome): NumberedOutcome {
  return out.outcome.ok ? withPart(out, withoutLostLinks(base.doc, out.outcome.next.doc)) : out;
}

/** `out` with a note for each thread that the write let reach a living word, on the block that lists it. */
function withReached(out: NumberedOutcome, reached: ReturnType<typeof rangesShown>["reached"]): NumberedOutcome {
  if (!out.outcome.ok || reached.length === 0) return out;
  const { next } = out.outcome;
  const bound = bindAnchors(viewOf(next.doc), next.anchors);
  const [on, stay] = [listedUnder(bound), staysOnAccept(bound.view.wdoc)];
  const notes = reached.flatMap(({ id, word }): ReceiptNote[] => {
    const anchor = on.get(id);
    return anchor === undefined ? [] : [{ note: "thread_moved", anchor, words: word, ...(stay.has(id) ? { stays: true as const } : {}) }];
  });
  return { ...out, outcome: { ...out.outcome, notes: [...out.outcome.notes, ...notes] } };
}

/** `out` with the document another pass made of it, and the parts that pass changed. */
function withPart(out: NumberedOutcome, r: { readonly doc: OpenDocument; readonly parts: readonly PartName[] }): NumberedOutcome {
  if (!out.outcome.ok || r.parts.length === 0) return out;
  const { next, effect } = out.outcome;
  const parts = [...effect.parts, ...r.parts.filter((p) => !effect.parts.includes(p))];
  const outcome = { ...out.outcome, next: { ...next, doc: r.doc }, effect: { ...effect, parts } };
  return { ...out, outcome };
}

/**
 * applyOps with each operation's id given, as a replay of a proposal gives them. One refused for a pending move of the
 * author's own goes on from that move's two changes (own-moves.ts).
 */
export const applyNumbered = (base: DocState, ops: readonly Numbered[], ctx: ApplyContext): NumberedOutcome => atOnce(applySteps(base, ops, ctx));

/** As applyNumbered, in steps. */
export function* applySteps(base: DocState, ops: readonly Numbered[], ctx: ApplyContext): Steps<NumberedOutcome> {
  const out = yield* applied(base, ops, ctx);
  const cut = out.outcome.ok ? null : withMoveCut(base, out.outcome.reason, ctx.stamp);
  return cut === null ? out : yield* applySteps(cut, ops, ctx);
}

/** The batch applied to `base` as it stands; foreign-kept.ts's refusal last. */
function* applied(base: DocState, ops: readonly Numbered[], ctx: ApplyContext): Steps<NumberedOutcome> {
  yield* viewSteps(base.doc);
  yield;
  const done = tidied(base, reviewed(base, ops, ctx) ?? (yield* written(base, ops, ctx)));
  yield;
  if (!done.outcome.ok || ops.some((o) => o.op.op === "review_revisions")) return done;
  const shown = rangesShown(base.doc, done.outcome.next.doc, ctx);
  yield;
  const out = withReached(withPart(done, shown), shown.reached);
  yield;
  if (!out.outcome.ok) return out;
  const theirs = foreignTaken(base, out.outcome.next, ctx.stamp, out.outcome.effect, ops);
  return theirs === null ? out : refused(theirs.reason, theirs.index);
}

function* written(base: DocState, ops: readonly Numbered[], ctx: ApplyContext): Steps<NumberedOutcome> {
  let bound;
  try {
    bound = bindAnchors(viewOf(base.doc), base.anchors);
  } catch (error) {
    if (error instanceof AnchorMapMismatch)
      return refused(fault(`base anchors: ${error.message}`), null);
    throw error;
  }
  const c = {
    state: base,
    bound,
    wdoc: bound.view.wdoc,
    stamp: ctx.stamp,
    parts: applyParts(ctx),
    literal: ctx.policy.literalText === true,
    drops: ctx.policy.dropBlocks === true,
    ...(ctx.policy.ownLists === undefined ? {} : { ownLists: ctx.policy.ownLists }),
    ...(ctx.policy.ownTable === undefined ? {} : { ownTable: ctx.policy.ownTable }),
    ...(ctx.policy.tablesAsTyped === undefined ? {} : { tablesAsTyped: true as const }),
    ...(ctx.policy.stylesAsDefined === undefined ? {} : { stylesAsDefined: true as const }),
    tracked: ctx.mode === "tracked",
    ...(ctx.images === undefined ? {} : { images: ctx.images }),
  };
  const planned = planBatch(c, ops, ctx);
  if (!planned.ok) return refused(planned.reason, planned.index);
  yield;
  const plain = writePlans(base, c.wdoc, planned.plans, ctx);
  yield;
  if (!plain.ok) return refused(plain.reason, null);
  yield* documentSteps(plain.doc);
  yield;
  const stood = referencesKept(plain.doc, ctx);
  const left = withoutLostNotes(base.doc, stood.doc);
  const shorn = left.keys.size === 0 ? [] : c.wdoc.stories.flatMap((s) => (s.scope === "fn" || s.scope === "en" ? [s.part] : []));
  const done = { ...plain, doc: left.doc, effect: { ...plain.effect, parts: [...new Set([...plain.effect.parts, ...stood.parts, ...shorn])] } };
  yield* viewSteps(done.doc);
  yield;
  const notesGo = takenNotes(bound, done.doc, done.effect, left.keys);
  yield;
  const ordered = notesInOrder(bound.view.wdoc, done.doc);
  if (ordered === null) return refused(fault("the notes' ids no longer read"), null);
  const first = {
    ...done,
    doc: ordered.doc,
    effect: {
      ...done.effect,
      deleted: [...done.effect.deleted, ...notesGo],
      parts: [...done.effect.parts, ...ordered.parts],
    },
  };
  let anchors;
  try {
    anchors = inheritAnchors(base.anchors, first.effect, ctx.draft, storyParts(bound.view, first.doc));
  } catch (error) {
    if (error instanceof AnchorMapMismatch)
      return refused(fault(`anchors: ${error.message}`), null);
    throw error;
  }
  const drafted: DocState = { doc: first.doc, anchors };
  yield* viewSteps(first.doc);
  yield;
  if (!binds(drafted)) return refused(fault("the written draft and its anchors differ"), null);
  // The lines of a PDF are set in their directions once all are written (DocPolicy.tablesAsTyped).
  const turned =
    ctx.policy.tablesAsTyped === true
      ? { ...first, state: drafted, notes: [] }
      : withDirections(base, drafted, first, ctx);
  if (turned === null) return refused(fault("a part no longer reads with its words' directions"), null);
  yield* viewSteps(turned.state.doc);
  yield;
  const refs = yield* refsSteps(base, turned.state, turned, ops[0]?.id ?? ctx.firstOp, ctx);
  yield;
  if (refs === null) return refused(fault("the cross-references' part no longer reads"), null);
  const tracked = refs.state;
  const written = { ...first, effect: refs.effect, perOp: refs.perOp };
  const notes = [
    ...staying(notesOf(planned.plans), planned.plans, written.effect, tracked.doc),
    ...refs.notes,
    ...turned.notes,
  ];
  // The engine's own keeps (SetParagraph.rule) are written direct in a tracked draft too: none is the agent's to review.
  // A revision that also records an op of the agent's, as two formats of one paragraph write one, stays tracked.
  const keysOf = (rule: boolean): RevisionKey[] =>
    ops.flatMap((o) =>
      (o.op.op === "set_paragraph" && o.op.rule === true) === rule
        ? (written.perOp.get(o.id) ?? [])
        : [],
    );
  const agents = new Set(keysOf(false));
  const ruled = new Set(keysOf(true).filter((k) => !agents.has(k)));
  if (ctx.mode === "tracked" && ruled.size === 0)
    return {
      outcome: { ok: true, next: tracked, effect: written.effect, notes },
      perOp: written.perOp,
      decisions: new Map(),
    };
  if (ctx.mode === "tracked") {
    const direct = yield* acceptSteps(tracked, [...ruled]);
    const next: DocState = { doc: direct.doc, anchors: tracked.anchors };
    if (!binds(next)) return refused(fault("the kept draft and its anchors differ"), null);
    const effect: OpEffect = {
      ...written.effect,
      revisions: written.effect.revisions.filter((k) => !ruled.has(k)),
      parts: [...written.effect.parts, ...rewritten(tracked, direct, written.effect.parts)],
    };
    const perOp = new Map(
      [...written.perOp].map(([k, keys]): [OpId, RevisionKey[]] => [
        k,
        keys.filter((x) => !ruled.has(x)),
      ]),
    );
    return { outcome: { ok: true, next, effect, notes }, perOp, decisions: new Map() };
  }
  // The tracked draft already shows the accepted one's blocks but a deleted column's cells, the comments the acceptance
  // takes and the headers and footers that go with a section break, so its anchors carry over exactly, each retired by
  // the op that deleted its block.
  const accepted = withEmptiedLooks(base, yield* acceptSteps(tracked, written.effect.revisions), written.effect);
  yield* viewSteps(accepted.doc);
  yield;
  const by = written.effect.deleted[0]?.op ?? ops[0]?.id ?? ctx.firstOp;
  const gone = [...(written.directDeleted ?? []), ...takenComments(tracked, accepted, by)];
  const kept =
    gone.length === 0
      ? tracked.anchors
      : inheritAnchors(
          tracked.anchors,
          { ...NO_EFFECT, deleted: gone },
          ctx.draft,
          storyParts(viewOf(tracked.doc), accepted.doc),
        );
  yield;
  const settled = notesInOrder(readDocument(tracked.doc), accepted.doc);
  yield;
  if (settled === null) return refused(fault("the notes' ids no longer read"), null);
  const next: DocState = { doc: settled.doc, anchors: kept };
  if (!binds(next)) return refused(fault("the accepted draft and its anchors differ"), null);
  const effect: OpEffect = {
    ...written.effect,
    revisions: [],
    deleted: [...written.effect.deleted, ...gone],
    parts: [
      ...written.effect.parts,
      ...rewritten(tracked, accepted, written.effect.parts),
      ...settled.parts,
    ],
  };
  const perOp = new Map([...written.perOp.keys()].map((k): [OpId, RevisionKey[]] => [k, []]));
  const asked = new Set(effect.comments.flatMap((c) => (c.action === "delete" ? [c.id] : [])));
  const taken = takenThreads(base, accepted, true, asked);
  return {
    outcome: { ok: true, next, effect, notes: [...notes, ...taken] },
    perOp,
    decisions: new Map(),
  };
}

/** Applies a batch to a draft. Operation k of the batch has id ctx.firstOp + k. */
export function applyOps(base: DocState, batch: OpBatch, ctx: ApplyContext): ApplyOutcome {
  const ops = batch.ops.map((op, k): Numbered => ({ op, id: (ctx.firstOp + k) as OpId }));
  return applyNumbered(base, ops, ctx).outcome;
}
