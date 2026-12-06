// What the drafts support, in every format: each target a draft changed as its core names it, what its core knows is
// left unverified, and what the ledger knows was not done. The claim the drafts support (the formats' fix.ts) and a
// built closing call's record (built.ts) are both read from here, so the tool states one list.
import type { BuiltChange, ClaimedGap, TurnLedger } from "@agentic-office/contracts";
import { ledgerOf, type KernelState, type Parts } from "./state.ts";

export interface Supported {
  readonly changes: readonly BuiltChange[];
  readonly unverified: readonly string[];
  readonly notDone: readonly ClaimedGap[];
  /** What changed with the changes and is none of its own (FormatCore.alsoChanged). */
  readonly also: readonly string[];
}

/** Each open refusal, displaced operation and unanswered call of a ledger, as notDone names it. */
export function ledgerGaps(ledger: TurnLedger): ClaimedGap[] {
  return [
    ...ledger.openRefusals.map((o) => ({
      what: o.at ?? o.asked,
      why: `refused with ${o.code}`,
      on: `call ${o.call}`,
    })),
    ...ledger.displaced.map((x) => ({
      what: x.yours,
      why: `displaced by ${x.actor.author}`,
      on: String(x.anchor),
    })),
    ...ledger.unknownCalls.map((call) => ({
      what: "a call with no answer",
      why: "unknown",
      on: `call ${call}`,
    })),
  ];
}

export function supportedOf<X extends Parts>(s: KernelState<X>): Supported {
  const changes: BuiltChange[] = [];
  const unverified: string[] = [];
  const notDone: ClaimedGap[] = [];
  const also: string[] = [];
  for (const view of s.docs.values()) {
    also.push(...(view.core.alsoChanged?.(view) ?? []));
    for (const c of view.core.netChanges(view))
      changes.push({
        doc: view.name,
        anchor: c.anchor,
        now: c.now,
        what: c.what ?? null,
        excerpt: c.excerpt ?? null,
      });
    unverified.push(...(view.core.unverified?.(view) ?? []));
    notDone.push(...ledgerGaps(ledgerOf(s, view)));
  }
  return { changes, unverified, notDone, also };
}
