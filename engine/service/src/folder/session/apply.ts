// A save's apply and its take-back: each batch through DocSession.apply, the one write path. The core is
// deterministic, so a batch the trial passed applies unless a person committed in between; then the batches before it
// are taken back by one revert_ops through the same door, which v1 makes exact, and the save answers with the
// person's change. A failed read-back takes the save's batches back the same way. A save is all or none.
import type { Applied, DocSession, OpBatch, Refused } from "@agentic-office/contracts";
import type { AnchorId, CallId, DocOp, DraftRev, FileId, OpId } from "@agentic-office/types";
import { wordAnchor } from "./groups.ts";

export interface DocBatches {
  readonly file: FileId;
  readonly batches: readonly OpBatch[];
  /** A batch as sent once the batches before it applied: the blocks they made by their anchors. */
  readonly resolve?: (batch: OpBatch, done: readonly Applied[]) => OpBatch;
}
export interface AppliedDoc {
  readonly file: FileId;
  readonly receipts: readonly Applied[];
  /** The batches as applied, each on the draft it was sent on. */
  readonly sent: readonly OpBatch[];
}
export type Applying =
  | { readonly ok: true; readonly docs: readonly AppliedDoc[] }
  | {
      readonly ok: false;
      readonly file: FileId;
      readonly batch: number;
      readonly refused: Refused;
    };

/** The ops a doc's receipts applied, which a take-back reverts. */
const opsOf = (receipts: readonly Applied[]): OpId[] =>
  receipts.flatMap((r) => r.asked.map((a) => a.op));

/** Each batch on the draft before it moved: a person's commit since the plan moves the draft, and the base rule follows it. */
const rebased = (b: OpBatch, draft: DraftRev): OpBatch => ({ ...b, base: draft });

const targets = (ops: readonly DocOp[]): AnchorId[] =>
  ops.flatMap((op) =>
    op.op === "delete_blocks" ? op.targets.map((t) => t.anchor) : "anchor" in op ? [op.anchor] : [],
  );

/**
 * A batch that applied on a draft a person's version had moved: the core's base rule saw only this batch's own
 * targets, so a later batch could land on the person's text. The save answers as the base rule would have, with the
 * person's change on a block the save touches, else their first.
 */
function stale(r: Applied, expected: DraftRev, planned: readonly OpBatch[]): Refused {
  const note = r.changedSinceBase.at(-1);
  const mine = new Set(targets(planned.flatMap((b) => b.ops)));
  const hit = note?.blocks.find((b) => mine.has(wordAnchor(b.anchor))) ?? note?.blocks[0];
  return {
    outcome: "refused",
    written: false,
    call: r.call,
    draft: r.draft.after,
    reason: {
      code: "stale_target",
      anchor: wordAnchor(hit?.anchor ?? ("" as AnchorId)),
      base: expected,
      current: r.draft.before,
      textNow: hit?.now ?? "",
      by: { kind: "person", actor: note?.actor ?? r.actor },
    },
    changedSinceBase: r.changedSinceBase,
    turn: r.turn,
    next: "fix_input_and_resend",
    sendInstead: null,
  };
}

/** Takes back every batch these docs applied, newest document first, but the ops in `displaced`, which are not live. */
export async function takeBack(
  doc: DocSession,
  applied: readonly AppliedDoc[],
  call: CallId,
  displaced: ReadonlySet<OpId> = new Set(),
): Promise<void> {
  for (const d of [...applied].reverse()) {
    const ops = opsOf(d.receipts).filter((op) => !displaced.has(op));
    const last = d.receipts.at(-1);
    if (ops.length === 0 || last === undefined) continue;
    const back = await doc.apply(
      d.file,
      { base: last.draft.after, ops: [{ op: "revert_ops", ops }] },
      call,
    );
    if (back.result.outcome !== "applied")
      throw new Error(`a take-back of ${d.file} was not applied: ${JSON.stringify(back.result)}`);
  }
}

/** Every document's batches in order; on a refusal, the batches already applied are taken back. */
export async function applyAll(
  doc: DocSession,
  docs: readonly DocBatches[],
  call: CallId,
): Promise<Applying> {
  const done: AppliedDoc[] = [];
  for (const d of docs) {
    const receipts: Applied[] = [];
    const sent: OpBatch[] = [];
    for (const [i, planned] of d.batches.entries()) {
      const before = receipts.at(-1)?.draft.after;
      const filled = d.resolve === undefined ? planned : d.resolve(planned, receipts);
      const batch = before === undefined ? filled : rebased(filled, before);
      const out = await doc.apply(d.file, batch, call);
      if (out.result.outcome === "unknown")
        throw new Error("a session in this process answered UNKNOWN");
      if (out.result.outcome === "refused") {
        await takeBack(doc, [...done, { file: d.file, receipts, sent }], call);
        return { ok: false, file: d.file, batch: i, refused: out.result };
      }
      receipts.push(out.result);
      sent.push(batch);
      if (out.result.draft.before !== (before ?? planned.base)) {
        await takeBack(doc, [...done, { file: d.file, receipts, sent }], call);
        return {
          ok: false,
          file: d.file,
          batch: i,
          refused: stale(out.result, before ?? planned.base, d.batches),
        };
      }
    }
    done.push({ file: d.file, receipts, sent });
  }
  return { ok: true, docs: done };
}
