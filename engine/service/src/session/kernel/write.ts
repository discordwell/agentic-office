// The one write path in every format: idempotency by proposal and normalized operations, the base rule, the
// operation limit, the format's apply, then the reopen and the effect guard before the draft moves. A refusal
// never writes. `attempt` runs the checks and `commit` moves a draft, so a trial runs the same steps.
import type {
  ApplyContext,
  AppliedEnvelope,
  FormatApplied,
  FormatApply,
  FormatNote,
  Landing,
  OpenRefusal,
  RefusalReason,
  Refused,
} from "@agentic-office/contracts";
import { giveWay } from "@agentic-office/contracts/turns";
import type { CallId, DraftRev, IdempotencyKey } from "@agentic-office/types";
import { applyContext } from "./docs.ts";
import { refuse } from "./refuse.ts";
import {
  closeRefusals,
  fromEarlierTurn,
  ledgerOf,
  type Draft,
  type KernelState,
  type Parts,
} from "./state.ts";

type Input = Readonly<Record<string, unknown>>;
export type Applied<X extends Parts> = FormatApplied<X["format"]>;

export interface WriteCall<X extends Parts> {
  readonly call: CallId;
  readonly tool: OpenRefusal["tool"];
  /** The input after repairs, which a corrected call starts from. */
  readonly original: Input;
  readonly notes: readonly FormatNote<X["format"]>[];
}

/** A batch that passed every check, ready to move a draft. */
export interface Passed<X extends Parts> {
  readonly ok: true;
  readonly batch: X["batch"];
  /** The base rule's notes. */
  readonly notes: readonly FormatNote<X["format"]>[];
  readonly ctx: ApplyContext;
  readonly entries: (FormatApply<X["state"], X["format"]> & { readonly ok: true })["entries"];
  readonly landing: Landing<X["state"], X["target"], X["format"]>;
}
export type Tried<X extends Parts> =
  | Passed<X>
  /**
   * `index`: the op of the batch the format's apply refused, when it names one. `also`: its further refusals of that op,
   * where the format names each.
   */
  | {
      readonly ok: false;
      readonly reason: RefusalReason;
      readonly index?: number | null;
      readonly also?: readonly RefusalReason[] | undefined;
    };

/** A batch's answer, and what a refusal is about. */
export interface Answer<X extends Parts> {
  readonly result: Applied<X> | Refused;
  /** The op of the batch the refusal is about, when the format's apply named one. */
  readonly op: number | null;
  /** The further refusals of that op, where the format names each: a set's other cells. */
  readonly also?: readonly RefusalReason[];
}

/** The operation limit of DocPolicy, over the live ops and `size` more. */
export function overLimit<X extends Parts>(
  s: KernelState<X>,
  doc: Draft<X>,
  size: number,
): RefusalReason | null {
  const landed = doc.entries.filter((e) => e.state === "live").length;
  if (landed + size <= s.deps.policy.maxOpsPerTurn) return null;
  return {
    code: "limit_exceeded",
    limit: "ops_per_turn",
    max: s.deps.policy.maxOpsPerTurn,
    got: landed + size,
  };
}

/**
 * A trial's passed attempts by the draft state they ran on, and what else they read. A folder save tries its batches on
 * a copy of the draft, then applies them to the draft in the same states: the second attempt takes the first's result,
 * so a save applies, reopens and checks each batch once. It takes it out, since each holds the draft it made: kept, the
 * first draft of a turn would hold every later one.
 */
const PASSED = new WeakMap<
  object,
  Map<string, { readonly base: unknown; readonly passed: unknown }>
>();

const attemptKey = <X extends Parts>(doc: Draft<X>, batch: X["batch"], call: CallId): string =>
  JSON.stringify([
    call,
    doc.draft,
    doc.nextOp,
    doc.entries.length,
    doc.mode,
    doc.proposal,
    doc.displaced,
    batch,
  ]);

const stateOf = <X extends Parts>(doc: Draft<X>): object | null =>
  typeof doc.state === "object" ? doc.state : null;

/** The checks of the one write path, in order, on `doc` as it stands, or what a trial of the batch there passed. */
export async function attempt<X extends Parts>(
  s: KernelState<X>,
  doc: Draft<X>,
  batch: X["batch"],
  call: CallId,
): Promise<Tried<X>> {
  const state = stateOf(doc);
  const tried = state === null ? undefined : PASSED.get(state);
  if (tried === undefined) return attemptNow(s, doc, batch, call);
  const key = attemptKey(doc, batch, call);
  const had = tried.get(key);
  if (had === undefined || had.base !== doc.base) return attemptNow(s, doc, batch, call);
  tried.delete(key);
  return had.passed as Passed<X>;
}

/** An attempt of a trial, whose result the write of the same batch takes. */
export async function attemptKept<X extends Parts>(
  s: KernelState<X>,
  doc: Draft<X>,
  batch: X["batch"],
  call: CallId,
): Promise<Tried<X>> {
  const state = stateOf(doc);
  const tried = await attempt(s, doc, batch, call);
  if (tried.ok && state !== null) {
    const m = PASSED.get(state) ?? new Map<string, { base: unknown; passed: unknown }>();
    m.set(attemptKey(doc, batch, call), { base: doc.base, passed: tried });
    PASSED.set(state, m);
  }
  return tried;
}

/** The checks run. Nothing moves. */
async function attemptNow<X extends Parts>(
  s: KernelState<X>,
  doc: Draft<X>,
  batch: X["batch"],
  call: CallId,
): Promise<Tried<X>> {
  const rule = doc.core.resolve(doc, batch);
  if (!rule.ok) return rule;
  const limit = overLimit(s, doc, doc.core.size(rule.batch));
  if (limit !== null) return { ok: false, reason: limit };
  const ctx = applyContext(s, doc, doc.draft + 1);
  const r = await doc.core.apply(doc, rule.batch, ctx, call);
  if (!r.ok) return { ok: false, reason: r.reason, index: r.index, also: r.also };
  const reopened = await doc.core.reopen(r.next);
  if (!reopened.ok)
    return {
      ok: false,
      reason: { code: "core_fault", guard: "post_write_check", id: reopened.refusal.reason },
    };
  const fault = await doc.core.verify(doc.state, reopened.state, r.effect);
  if (fault !== null)
    return { ok: false, reason: { code: "core_fault", guard: "effect_mismatch", id: fault } };
  await giveWay();
  return {
    ok: true,
    batch: rule.batch,
    notes: fromEarlierTurn(doc, rule.notes),
    ctx,
    entries: r.entries,
    landing: doc.core.land(doc, reopened.state, rule.batch, r, ctx),
  };
}

export function envelope<X extends Parts>(
  s: KernelState<X>,
  doc: Draft<X>,
  w: WriteCall<X>,
  key: IdempotencyKey,
  before: DraftRev,
  notes: readonly FormatNote<X["format"]>[],
): AppliedEnvelope<FormatNote<X["format"]>> {
  return {
    outcome: "applied",
    call: w.call,
    key,
    replayed: false,
    actor: s.actor,
    via: "core",
    draft: { before, after: doc.draft },
    notes,
    changedSinceBase: [...doc.changedSinceBase],
    turn: ledgerOf(s, doc),
  };
}

/** Moves `doc` by a batch that passed, and returns its receipt. */
export function commit<X extends Parts>(
  s: KernelState<X>,
  doc: Draft<X>,
  w: WriteCall<X>,
  key: IdempotencyKey,
  passed: Passed<X>,
): Applied<X> {
  const before = doc.draft;
  doc.state = passed.landing.state;
  doc.draft = passed.ctx.draft;
  doc.nextOp += doc.core.size(passed.batch);
  doc.entries.push(...passed.entries);
  doc.history.push({ draft: passed.ctx.draft, ...passed.landing.history });
  closeRefusals(doc, w.tool, doc.core.targets(passed.batch));
  const notes = [...w.notes, ...passed.notes, ...passed.landing.notes];
  return passed.landing.receipt(envelope(s, doc, w, key, before, notes));
}

export function replayed<X extends Parts>(
  s: KernelState<X>,
  doc: Draft<X>,
  stored: Applied<X>,
  call: CallId,
): Applied<X> {
  return {
    ...stored,
    call,
    replayed: true,
    draft: { before: doc.draft, after: doc.draft },
    changedSinceBase: [...doc.changedSinceBase],
    turn: ledgerOf(s, doc),
  };
}

/** The stored receipt answers a repeat only while every op it applied is live. */
async function repeat<X extends Parts>(
  s: KernelState<X>,
  doc: Draft<X>,
  key: IdempotencyKey,
  w: WriteCall<X>,
): Promise<Applied<X> | Refused | null> {
  const stored = await doc.core.stored(key);
  if (stored === undefined) return null;
  const ops = new Set<number>(stored.asked.map((a) => a.op));
  const mine = doc.entries.filter((e) => ops.has(e.op));
  if (mine.length > 0 && mine.every((e) => e.state === "live"))
    return replayed(s, doc, stored, w.call);
  const displaced = doc.displaced.find((d) => ops.has(d.op));
  if (displaced !== undefined)
    return refuse(
      s,
      doc,
      w.call,
      w.tool,
      { code: "reapply_displaced", anchor: displaced.anchor, displaced },
      w.original,
    );
  return null;
}

/** The write's answer. */
export async function applyBatch<X extends Parts>(
  s: KernelState<X>,
  doc: Draft<X>,
  batch: X["batch"],
  w: WriteCall<X>,
): Promise<Answer<X>> {
  const key = doc.core.key(doc.proposal, batch);
  s.calls.set(w.call, { seq: ++s.seq, tool: w.tool, file: doc.file, key });
  const again = await repeat(s, doc, key, w);
  if (again !== null) return { result: again, op: null };
  const tried = await attempt(s, doc, batch, w.call);
  if (!tried.ok)
    return {
      result: await refuse(s, doc, w.call, w.tool, tried.reason, w.original),
      op: tried.index ?? null,
      also: tried.also ?? [],
    };
  const receipt = commit(s, doc, w, key, tried);
  await doc.core.journal(doc.proposal, { batch: tried.batch, receipt, entries: tried.entries });
  return { result: receipt, op: null };
}
