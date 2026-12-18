// replay: a proposal's draft is its base plus its live operations, applied call by call as they were sent, so the
// same base and entries give the same bytes, and reverting an operation is replaying without it. A live operation
// that no longer applies once another is reverted blocks the revert.
import type {
  ApplyContext,
  DocState,
  ProposalEntry,
  ReplayOutcome,
  ReviewDecision,
} from "@agentic-office/contracts";
import type { OpId, RevisionKey } from "@agentic-office/types";
import { applyNumbered } from "../ops/apply.ts";
import { idFloor } from "../revisions/write/index.ts";

/** Consecutive live entries of one call: the batches as they were sent, less what is no longer live. */
export function liveGroups(entries: readonly ProposalEntry[]): ProposalEntry[][] {
  const out: ProposalEntry[][] = [];
  for (const e of entries) {
    if (e.state !== "live") continue;
    const last = out.at(-1);
    if (last !== undefined && last[0]?.call === e.call) last.push(e);
    else out.push([e]);
  }
  return out;
}

export interface Replayed {
  readonly ok: boolean;
  readonly state: DocState;
  /** The revisions each applied operation wrote. */
  readonly revisions: ReadonlyMap<OpId, readonly RevisionKey[]>;
  /** What each applied review decided. */
  readonly decisions: ReadonlyMap<OpId, readonly ReviewDecision[]>;
  /** The operations left out because they were refused, in order. */
  readonly failed: readonly OpId[];
}

/**
 * Applies the groups in order. A group that is refused is applied one operation at a time, and each operation that
 * is still refused is left out and reported, so every dependent of a revert is found in one pass. Every block the
 * groups delete retires its anchor in ctx.draft, the draft the replay makes. Their new ids are above the base's.
 */
export function applyGroups(
  base: DocState,
  groups: readonly ProposalEntry[][],
  ctx: ApplyContext,
): Replayed {
  // The proposal's own operations were checked against displaced values when they were sent.
  const replaying: ApplyContext = { ...ctx, displaced: [], floor: idFloor(base.doc, ctx.floor) };
  let state = base;
  const revisions = new Map<OpId, readonly RevisionKey[]>();
  const decisions = new Map<OpId, readonly ReviewDecision[]>();
  const failed: OpId[] = [];
  const run = (group: readonly ProposalEntry[]): boolean => {
    const r = applyNumbered(
      state,
      group.map((e) => ({ op: e.source, id: e.op })),
      replaying,
    );
    if (!r.outcome.ok) return false;
    state = r.outcome.next;
    for (const [op, keys] of r.perOp) revisions.set(op, keys);
    for (const [op, made] of r.decisions) decisions.set(op, made);
    return true;
  };
  for (const group of groups) {
    if (run(group)) continue;
    for (const e of group) if (!run([e])) failed.push(e.op);
  }
  return { ok: failed.length === 0, state, revisions, decisions, failed };
}

export function replay(
  base: DocState,
  entries: readonly ProposalEntry[],
  ctx: ApplyContext,
): ReplayOutcome {
  const r = applyGroups(base, liveGroups(entries), ctx);
  if (r.ok) return { ok: true, state: r.state };
  const first = Math.min(...r.failed);
  const reverted = entries.filter((e) => e.state === "reverted");
  const blocker = reverted.filter((e) => e.op < first).at(-1) ?? reverted.at(-1);
  return {
    ok: false,
    reason: { code: "revert_blocked", op: blocker?.op ?? (first as OpId), dependents: r.failed },
  };
}
