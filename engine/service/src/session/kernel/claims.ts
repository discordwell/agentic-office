// The claim judged by each core over its own drafts. A kernel of one core hands it the whole claim. In a session of
// several formats each claimed change goes to the core whose draft holds its anchor, now or as a change it made, so a
// Word anchor is never judged against a deck; a change no draft holds goes to the first draft's core, which says so.
// T2's changes by text and every other part of the claim go to each core as they are. Whether the outcome fits is the
// session's: "edited" when a draft of any core changed, judged once over them all.
import type {
  ClaimJudging,
  ClaimMismatch,
  ReceiptNote,
  TurnClaim,
} from "@agentic-office/contracts";
import type { CoreOf, Draft, KernelState, Parts } from "./state.ts";

export type Judging<X extends Parts> = ClaimJudging<X["state"], X["target"], X["format"]>;
type Change = Extract<TurnClaim, { readonly outcome: "edited" }>["changes"][number];

const bare = (a: string): string => a.trim().replace(/^\{(.*)\}$/u, "$1");

function holds<X extends Parts>(core: CoreOf<X>, d: Draft<X>, anchor: string): boolean {
  return (
    (core.lineText?.(d, anchor) ?? null) !== null ||
    core.netChanges(d).some((c) => c.anchor === anchor)
  );
}

/** Each core with the part of the claim its drafts hold, and its own drafts; one core takes the whole claim. */
function byCore<X extends Parts>(
  s: KernelState<X>,
  j: Judging<X>,
): { readonly core: CoreOf<X>; readonly judging: Judging<X> }[] {
  const drafts = [...s.docs.values()];
  const cores = [...new Set(drafts.map((d) => d.core))];
  const lead = cores[0] ?? s.cores[0];
  if (lead === undefined) return [];
  if (cores.length <= 1) return [{ core: lead, judging: j }];
  const owner = (c: Change): CoreOf<X> =>
    cores.find((core) => drafts.some((d) => d.core === core && holds(core, d, bare(c.anchor)))) ??
    lead;
  return cores.map((core) => ({
    core,
    judging: {
      ...j,
      claim:
        j.claim.outcome === "edited"
          ? { ...j.claim, changes: j.claim.changes.filter((c) => owner(c) === core) }
          : j.claim,
      byText: core === lead ? j.byText : [],
      drafts: j.drafts.filter((x) => drafts.find((d) => d.file === x.view.file)?.core === core),
    },
  }));
}

export function judgeByCore<X extends Parts>(
  s: KernelState<X>,
  j: Judging<X>,
): readonly ClaimMismatch[] {
  const parts = byCore(s, j);
  const [one] = parts;
  if (one === undefined || parts.length === 1) return one?.core.claims(one.judging) ?? [];
  const each = parts.flatMap((p) => p.core.claims(p.judging));
  const drafts = [...s.docs.values()];
  const changed = drafts.some((d) => d.core.netChanges(d).length > 0);
  const landed = j.drafts.reduce((n, d) => n + d.ledger.landed, 0);
  const once = new Set(["outcome_contradicts_receipts", "absence_without_search"]);
  return [
    ...((j.claim.outcome === "edited") !== changed
      ? [{ kind: "outcome_contradicts_receipts" as const, claimed: j.claim.outcome, landed }]
      : []),
    ...each.filter((m) => !once.has(m.kind)),
    ...(each.some((m) => m.kind === "absence_without_search")
      ? [{ kind: "absence_without_search" as const }]
      : []),
  ];
}

/** Each core's notes on a claim the check accepted, from its own part of the claim. */
export const claimNotesByCore = <X extends Parts>(
  s: KernelState<X>,
  j: Judging<X>,
): ReceiptNote[] => byCore(s, j).flatMap((p) => p.core.claimNotes?.(p.judging) ?? []);
