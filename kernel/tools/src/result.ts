// What a call reports beside its output: what it spent, and the session it started.
import type { SessionId } from "@agentic-office/ids";
import type { RunId } from "./contract.ts";

export interface ToolUsage {
  readonly sandboxSeconds?: number;
  readonly costMicros?: number;
  /** A provider's own quota units this call spent, as Gmail's per-method units. */
  readonly providerQuotaUnits?: number;
}

/** A session the tool started. */
export interface Spawned {
  readonly sessionId: SessionId;
  readonly runId: RunId;
}
