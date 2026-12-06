// doc.finish under T2 finish-with-writes: a claimed change may name its block by `now` alone, and a finish sent while
// a write refused since the last finish is still open and undisclosed is not judged and uses no attempt, at most
// twice a turn. The rule holds no message boundary: the host sees one call at a time, and a write refused in the
// finish's own message is always one refused since the last finish.
import {
  parseClaim,
  type ClaimedChange,
  type ClaimedChangeByText,
  type FinishInputWithWrites,
  type InputIssue,
  type OpenRefusal,
  type ReceiptNote,
  type TurnClaim,
} from "@agentic-office/contracts";
import type { CallId } from "@agentic-office/types";
// The claims check is the one implementation of the claim rules, which every format shares.
import { undisclosed } from "../../core/checks/claims.ts";
import { documents } from "./docs.ts";
import type { KernelState, Parts } from "./state.ts";

/**
 * doc.finish takes no `doc`: with one document in the session, one that names it is dropped as a repair. A built
 * closing closes every document of the turn, so there one that names any of them is dropped.
 */
export async function withoutDoc<X extends Parts>(
  s: KernelState<X>,
  raw: unknown,
  anyOf = false,
): Promise<{ readonly raw: unknown; readonly notes: readonly ReceiptNote[] }> {
  if (typeof raw !== "object" || raw === null || !("doc" in raw) || typeof raw.doc !== "string")
    return { raw, notes: [] };
  const all = await documents(s);
  const named = raw.doc.trim();
  if ((all.length !== 1 && !anyOf) || !all.some((d) => d.name === named || d.file === named))
    return { raw, notes: [] };
  const { doc, ...rest } = raw;
  return {
    raw: rest,
    notes: [{ note: "input_repaired", field: "doc", from: doc, to: "", rule: "one_document" }],
  };
}

/**
 * A deck session's edited or no_change claim may carry `text`, a note for the user those outcomes do not take: it is
 * dropped as a repair and said, not refused. A Word or workbook session keeps parseClaim's refusal.
 */
export function withoutNote<X extends Parts>(
  s: KernelState<X>,
  raw: unknown,
): { readonly raw: unknown; readonly notes: readonly ReceiptNote[] } {
  if (typeof raw !== "object" || raw === null || !("text" in raw) || typeof raw.text !== "string")
    return { raw, notes: [] };
  const outcome = "outcome" in raw ? raw.outcome : undefined;
  const deck = [...s.docs.values()].some((d) => d.core.format === "pptx");
  if (!deck || (outcome !== "edited" && outcome !== "no_change")) return { raw, notes: [] };
  const { text, ...rest } = raw;
  const note: ReceiptNote = {
    note: "input_repaired",
    field: "text",
    from: text,
    to: outcome,
    rule: "note_dropped",
  };
  return { raw: rest, notes: [note] };
}

/** Unjudged answers a turn gets; the next finish is judged as cc-mcp's. */
export const UNJUDGED_PER_TURN = 2;

export type ClaimOf =
  | {
      readonly ok: true;
      readonly claim: TurnClaim;
      readonly byText: readonly ClaimedChangeByText[];
    }
  | { readonly ok: false; readonly issues: readonly InputIssue[] };

/** A change parseClaim counts in place of one claimed by text, so its rule that a claim names a change still holds. */
const COUNTED: ClaimedChange = { anchor: "by-text", now: "", summary: "" };

/**
 * The claim, with its changes by text apart: parseClaim takes the anchored ones, the claims check the rest. `built`: a
 * built closing call's, whose changes are its assertions and may be none.
 */
export function claimOf(input: FinishInputWithWrites, built = false): ClaimOf {
  const { changes, ...rest } = input;
  const byText = (changes ?? []).filter((c) => c.anchor === undefined);
  const anchored = (changes ?? []).flatMap((c): ClaimedChange[] =>
    c.anchor === undefined ? [] : [{ ...c, anchor: c.anchor }],
  );
  const counted = changes?.map((c): ClaimedChange =>
    c.anchor === undefined ? COUNTED : { ...c, anchor: c.anchor },
  );
  const parsed = parseClaim(counted === undefined ? rest : { ...rest, changes: counted }, built);
  if (!parsed.ok) return parsed;
  const claim =
    parsed.claim.outcome === "edited" ? { ...parsed.claim, changes: anchored } : parsed.claim;
  return { ok: true, claim, byText };
}

/** The write calls refused since the turn's last doc.finish that are still open and not listed in notDone. */
export function openSinceLastFinish<X extends Parts>(
  s: KernelState<X>,
  call: CallId,
  claim: TurnClaim,
): CallId[] {
  const seqOf = (c: CallId): number => s.calls.get(c)?.seq ?? 0;
  const now = seqOf(call);
  const last = Math.max(
    0,
    ...[...s.calls.entries()]
      .filter(([c, seen]) => seen.tool === "doc.finish" && c !== call && seen.seq < now)
      .map(([, seen]) => seen.seq),
  );
  const open: OpenRefusal[] = [...s.docs.values()].flatMap((d) =>
    d.refusals.filter((r) => !r.closed && seqOf(r.open.call) > last).map((r) => r.open),
  );
  return undisclosed(claim.notDone, open).map((o) => o.call);
}
