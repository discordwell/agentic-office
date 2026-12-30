// A deck batch and its key; the types of DeckOp are in @agentic-office/types (types/src/deck.ts). One call is one
// batch, applied all or none, in fixed phases.
import {
  type CallId,
  type DeckOp,
  type DraftRev,
  type IdempotencyKey,
  type OpId,
  type ProposalId,
} from "@agentic-office/types";
import { keyOfNormalized } from "../idempotency.ts";
/** 1 to 400 ops. All or none. Every anchor and expect names draft `base`. */
export interface DeckBatch {
  readonly base: DraftRev;
  readonly ops: readonly DeckOp[];
  readonly note?: string;
}
/** A deck op as the proposal records it, with the base it was read at, so replay and doc.revert apply it again. */
export interface DeckSource {
  readonly deck: DeckOp;
  readonly base: DraftRev;
}
export interface DeckProposalEntry {
  readonly op: OpId;
  readonly call: CallId;
  readonly source: DeckSource;
  readonly state: "live" | "reverted" | "displaced";
}

/** Keys sorted and absent optionals left out, so two spellings of one operation hash alike. */
function canonical(value: unknown): unknown {
  if (Array.isArray(value)) return value.map(canonical);
  if (typeof value !== "object" || value === null) return value;
  return Object.fromEntries(
    Object.entries(value)
      .filter(([, v]) => v !== undefined)
      .sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0))
      .map(([k, v]) => [k, canonical(v)]),
  );
}

/** As for Word: over the normalized operations; base and note left out. */
export function deriveDeckIdempotencyKey(proposal: ProposalId, batch: DeckBatch): IdempotencyKey {
  return keyOfNormalized(proposal, batch.ops.map(canonical));
}

