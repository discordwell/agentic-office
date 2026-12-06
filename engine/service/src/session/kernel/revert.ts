// A revert in every format: the named ops become reverted and the draft is the base with the rest replayed by the
// format, as if the reverted ops had never been sent. A live op that no longer applies without them blocks the
// revert. As in write.ts, `attemptRevert` checks and `commitRevert` moves a draft.
import type {
  ApplyContext,
  FormatEntry,
  FormatNote,
  Landing,
  RefusalReason,
  Refused,
} from "@agentic-office/contracts";
import type { OpId } from "@agentic-office/types";
import { applyContext } from "./docs.ts";
import { refuse } from "./refuse.ts";
import {
  closeRefusals,
  fromEarlierTurn,
  type Draft,
  type KernelState,
  type Parts,
} from "./state.ts";
import { envelope, replayed, type Applied, type WriteCall } from "./write.ts";

function check<X extends Parts>(doc: Draft<X>, ops: readonly OpId[]): RefusalReason | null {
  const unknown = ops.filter((n) => !doc.entries.some((e) => e.op === n));
  if (unknown.length > 0)
    return {
      code: "invalid_input",
      issues: unknown.map((n) => ({
        path: "ops",
        problem: `op ${n} is not an op of this turn`,
        expected: "op numbers from your results",
        didYouMean: null,
      })),
    };
  if (!ops.some((n) => doc.entries.some((e) => e.op === n && e.state === "live")))
    return { code: "no_change", index: 0, why: "nothing_to_revert" };
  return null;
}

/** The reverted op a failed replay depends on: the last one before the first that failed. */
function blocked(reverted: readonly OpId[], failed: readonly OpId[]): RefusalReason {
  const first = Math.min(...failed);
  const before = reverted.filter((n) => n < first).at(-1) ?? reverted.at(-1) ?? (first as OpId);
  return { code: "revert_blocked", op: before, dependents: [...failed] };
}

export interface RevertPassed<X extends Parts> {
  readonly ok: true;
  readonly batch: X["batch"];
  readonly notes: readonly FormatNote<X["format"]>[];
  readonly ctx: ApplyContext;
  /** Every entry of the proposal after the revert. */
  readonly entries: readonly FormatEntry<X["format"]>[];
  /** The named ops that were live, which the revert made reverted. */
  readonly live: readonly OpId[];
  readonly landing: Landing<X["state"], X["target"], X["format"]>;
}
export type RevertTried<X extends Parts> =
  | RevertPassed<X>
  | { readonly ok: false; readonly reason: RefusalReason };

/** The checks of a revert of `ops`, then the format's replay, on `doc` as it stands. Nothing moves. */
export async function attemptRevert<X extends Parts>(
  s: KernelState<X>,
  doc: Draft<X>,
  batch: X["batch"],
  ops: readonly OpId[],
): Promise<RevertTried<X>> {
  const rule = doc.core.resolve(doc, batch);
  const problem = check(doc, ops);
  if (problem !== null) return { ok: false, reason: problem };
  if (!rule.ok) return rule;
  const live = ops.filter((n) => doc.entries.some((e) => e.op === n && e.state === "live"));
  const ctx = applyContext(s, doc, doc.draft + 1);
  const r = await doc.core.replay(doc, live, ctx);
  if (!r.ok)
    return {
      ok: false,
      reason:
        "failed" in r
          ? blocked(live, r.failed)
          : { code: "core_fault", guard: "effect_mismatch", id: r.fault },
    };
  return {
    ok: true,
    batch: rule.batch,
    notes: fromEarlierTurn(doc, rule.notes),
    ctx,
    entries: r.entries,
    live,
    landing: doc.core.reverted(doc, r.state, doc.nextOp as OpId),
  };
}

/** Moves `doc` by a revert of `ops` that passed, and returns its receipt. */
export function commitRevert<X extends Parts>(
  s: KernelState<X>,
  doc: Draft<X>,
  w: WriteCall<X>,
  key: Applied<X>["key"],
  ops: readonly OpId[],
  passed: RevertPassed<X>,
): Applied<X> {
  const before = doc.draft;
  doc.entries = [...passed.entries];
  doc.state = passed.landing.state;
  doc.draft = passed.ctx.draft;
  doc.nextOp += 1;
  doc.history.push({ draft: passed.ctx.draft, ...passed.landing.history });
  closeRefusals(
    doc,
    w.tool,
    ops.map((n) => `op:${n}`),
  );
  const notes = [...w.notes, ...passed.notes, ...passed.landing.notes];
  return passed.landing.receipt(envelope(s, doc, w, key, before, notes));
}

export async function revertBatch<X extends Parts>(
  s: KernelState<X>,
  doc: Draft<X>,
  batch: X["batch"],
  w: WriteCall<X>,
  ops: readonly OpId[],
): Promise<Applied<X> | Refused> {
  const key = doc.core.key(doc.proposal, batch);
  s.calls.set(w.call, { seq: ++s.seq, tool: w.tool, file: doc.file, key });
  const stored = await doc.core.stored(key);
  if (
    stored !== undefined &&
    ops.every((n) => doc.entries.some((e) => e.op === n && e.state === "reverted"))
  )
    return replayed(s, doc, stored, w.call);
  const tried = await attemptRevert(s, doc, batch, ops);
  if (!tried.ok) return refuse(s, doc, w.call, w.tool, tried.reason, w.original);
  const receipt = commitRevert(s, doc, w, key, ops, tried);
  await doc.core.journal(doc.proposal, {
    batch: tried.batch,
    receipt,
    entries: doc.entries.filter((e) => tried.live.includes(e.op)),
  });
  return receipt;
}
