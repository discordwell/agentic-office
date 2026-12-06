// The vocabulary of ToolCallContext.effect, a send to the outside.
import type { Sha256 } from "@agentic-office/ids";

export interface EffectIntent {
  /** Names this effect within its Run, the same on every replay: "<toolCallId>:send". */
  readonly key: string;
  /** Where it goes: a connector, a mailbox, a host. Ids only, never content. */
  readonly destination: string;
  /** A digest of the request as sent, so a replay can tell the same send from another. */
  readonly requestDigest: Sha256;
  /**
   * How the target dedups a repeated send. With a key, a send that may have gone out is retried with that key.
   * With none, it is never replayed blindly: the Run waits on `reconciliation`.
   */
  readonly idempotency: { readonly key: string } | { readonly none: true };
}

export type EffectReceiptState =
  /** The send returned, and this is what the target said. */
  | "sent"
  /** A reconciliation found the send had gone out. */
  | "confirmed_sent"
  /** A reconciliation found it had not, and it was not sent: an operator abandoned it. */
  | "abandoned"
  /** A test Run held it, and nothing was sent: a synthetic receipt. */
  | "intercepted";

export interface EffectReceipt {
  readonly key: string;
  readonly destination: string;
  readonly requestDigest: Sha256;
  readonly idempotencyKey: string | null;
  readonly state: EffectReceiptState;
  /** What the target returned, such as a message id. JSON, ids and numbers only. */
  readonly remote: unknown;
  /** How many times the send was attempted, the first included. */
  readonly attempts: number;
  /**
   * "send": it went out on its first attempt; "retry": on a retry with its idempotency key; "test_run":
   * a test Run held it.
   */
  readonly resolvedBy: "send" | "retry" | "receipt_query" | "operator" | "test_run";
  readonly at: string;
}

/**
 * abandoned: nothing was sent, and the receipt's state says why: an operator abandoned the send, or a
 * test Run held it ("intercepted"). A caller that handles abandoned handles a test Run.
 */
export type EffectOutcome<T> =
  | {
      readonly status: "sent";
      readonly value: T;
      readonly receipt: EffectReceipt;
      readonly replayed: boolean;
    }
  | { readonly status: "abandoned"; readonly receipt: EffectReceipt };

/**
 * What a reconciliation decided about a send that may have gone out to a target with no idempotency support:
 * a receipt query or an authorized operator found it sent, found it not sent so it may go once, or abandoned it.
 */
export type Reconciliation =
  | { readonly found: "sent"; readonly remote: unknown; readonly by: "receipt_query" | "operator" }
  | { readonly found: "not_sent"; readonly by: "receipt_query" | "operator" }
  | { readonly found: "abandon"; readonly by: "operator" };

/** ToolCallContext.effect: an external side effect, recorded as an intent before the send and a receipt after it. */
export type Effect = <T>(intent: EffectIntent, send: () => Promise<T>) => Promise<EffectOutcome<T>>;
