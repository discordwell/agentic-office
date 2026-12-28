// A built closing call (contracts' built.ts): the tool states what the turn changed, from the drafts, and the model
// states what it did not do and what it could not verify. A list it sends anyway is compared by each core's claims
// check and counted, and closes nothing and refuses nothing; only a failing hard check keeps the turn open, for one
// correction.
import {
  builtClaim,
  FinishInputBuiltWireSchema,
  type BuiltRecord,
  type ClaimMismatch,
  type ClosingMode,
  type DocTurnFinding,
  type FinishInput,
  type FinishInputBuiltWire,
  type FinishResult,
  type InputIssue,
} from "@agentic-office/contracts";
import {
  assertionText,
  invalidClaimText,
  reopenedText,
  statementText,
} from "@agentic-office/contracts/results";
import { giveWay } from "@agentic-office/contracts/turns";
import type { CallId } from "@agentic-office/types";
import { judgeByCore } from "./claims.ts";
import { closeTurn } from "./close.ts";
import { follow } from "./docs.ts";
import { claimOf } from "./finish-arm.ts";
import { KNOWN, parseInput, type FieldTable } from "./input.ts";
import { assertShowable, failingChecks, finding, heldOf, journalClaim, left } from "./judging.ts";
import { ledgerOf, type KernelState, type Parts } from "./state.ts";
import { supportedOf } from "./supported.ts";

export const closingOf = <X extends Parts>(s: KernelState<X>): ClosingMode =>
  s.deps.policy.closing ?? "stated";

/** The mismatches about a thing the model named. The others are the tool's to state, and the record states them. */
const ASSERTED: ReadonlySet<ClaimMismatch["kind"]> = new Set([
  "claimed_not_changed",
  "claimed_text_not_in_block",
  "claimed_text_of_deleted_block",
  "claimed_text_not_in_change",
  "claimed_text_not_unique",
  "question_without_evidence",
  "absence_without_search",
]);

const ASSERTION_FIELDS = ["doc", "anchor", "now", "summary"];
/** The built call's fields, for the input repair: a near miss of `assert` or `note` is repaired, as v1's are. */
export const BUILT_FIELDS: FieldTable = {
  ...KNOWN,
  "doc.finish": {
    "": [
      "outcome",
      "notDone",
      "unverified",
      "note",
      "assert",
      "changes",
      "why",
      "question",
      "text",
    ],
    "assert[]": ASSERTION_FIELDS,
    "changes[]": ASSERTION_FIELDS,
    "notDone[]": ["what", "why", "on"],
  },
};

/** The outcome the statement records: an "edited" that wrote nothing is recorded as no_change. */
const recorded = (sent: FinishInput["outcome"], changed: boolean): FinishInput["outcome"] =>
  sent === "edited" && !changed ? "no_change" : sent;

function recordOf<X extends Parts>(
  s: KernelState<X>,
  input: FinishInputBuiltWire,
  read: ReturnType<typeof builtClaim>,
  failed: number,
): BuiltRecord {
  const supported = supportedOf(s);
  return {
    changes: supported.changes,
    toolNotDone: supported.notDone,
    toolUnverified: supported.unverified,
    notDone: input.notDone ?? [],
    unverified: input.unverified ?? [],
    note: read.note,
    sent: input.outcome,
    asserted: read.asserted,
    failed,
    also: supported.also,
  };
}

/** A call parseInput or parseClaim refused: no outcome, and no attempt used. */
async function invalid<X extends Parts>(
  s: KernelState<X>,
  call: CallId,
  issues: readonly InputIssue[],
): Promise<FinishResult> {
  s.attempts.push({
    call,
    accepted: false,
    mismatches: [],
    outcome: null,
    invalid: issues,
    claim: null,
    byText: [],
  });
  await journalClaim(s, { kind: "claim", call, claim: null, result: "invalid" });
  return { accepted: false, invalid: issues, attemptsLeft: left(s) };
}

export async function builtOf<X extends Parts>(
  s: KernelState<X>,
  raw: unknown,
  call: CallId,
): Promise<FinishResult> {
  if (s.closed !== null) {
    const statement = s.closed.statement;
    return s.attempts.at(-1)?.accepted === true
      ? { accepted: true, statement }
      : { accepted: false, mismatches: [], failing: [], attemptsLeft: 0, statement };
  }
  s.calls.set(call, { seq: ++s.seq, tool: "doc.finish", file: null, key: null });
  s.reopened = false;
  const parsed = parseInput("doc.finish", FinishInputBuiltWireSchema, raw, BUILT_FIELDS);
  if (!parsed.ok) return invalid(s, call, parsed.issues);
  const read = builtClaim(parsed.value);
  const claim = claimOf(read.claim, true);
  if (!claim.ok) return invalid(s, call, claim.issues);
  for (const doc of s.docs.values()) await follow(s, doc);
  const failed = await failingChecks(s);
  await giveWay();
  const judging = {
    claim: claim.claim,
    byText: claim.byText,
    drafts: [...s.docs.values()].map((view) => ({ view, ledger: ledgerOf(s, view) })),
    searchedAbsent: s.searchedAbsent,
    writesSince: [],
  };
  // A list the model sent is compared with the record and counted, never a refusal: the record is the tool's.
  const differ = judgeByCore(s, judging).filter((m) => ASSERTED.has(m.kind)).length;
  await giveWay();
  const mismatches: ClaimMismatch[] = [];
  const accepted = failed.length === 0;
  const held = accepted ? [] : heldOf(s, mismatches);
  if (!accepted) assertShowable(mismatches, held, failed);
  const built = recordOf(s, parsed.value, read, differ);
  const outcome = recorded(parsed.value.outcome, built.changes.length > 0);
  s.attempts.push({
    call,
    accepted,
    mismatches,
    outcome,
    invalid: [],
    claim: claim.claim,
    byText: claim.byText,
  });
  await journalClaim(s, {
    kind: "claim",
    call,
    claim: claim.claim,
    result: accepted ? "accepted" : "failed_checks",
  });
  if (accepted)
    return { accepted: true, statement: await closeTurn(s, "claim_accepted", call), built };
  const attemptsLeft = left(s);
  const no = {
    accepted: false as const,
    mismatches,
    ...(held.length === 0 ? {} : { held }),
    failing: failed,
    attemptsLeft,
    built,
  };
  if (attemptsLeft > 0) return no;
  return { ...no, statement: await closeTurn(s, "closed_with_mismatch", call) };
}

/** A built closing call that closes the turn: the outcome the drafts support, with every gap the tools know. */
function closingCall<X extends Parts>(s: KernelState<X>): DocTurnFinding["fix"] {
  const supported = supportedOf(s);
  const input: Record<string, unknown> =
    supported.changes.length > 0
      ? { outcome: "edited" }
      : { outcome: "no_change", why: "already_satisfied" };
  if (supported.notDone.length > 0) input["notDone"] = supported.notDone;
  return { tool: "doc.finish", input };
}

/**
 * The end-of-turn check's claim findings in built mode: each assertion the last closing call made that the document
 * does not bear out, or no closing call at all; each fixed by a closing call that asserts nothing.
 */
export function builtFindings<X extends Parts>(s: KernelState<X>): DocTurnFinding[] {
  const last = s.attempts.at(-1);
  const fix = closingCall(s);
  if (s.reopened) {
    const landed = supportedOf(s).changes.length;
    return [
      finding("claims.missing", reopenedText(landed), { kind: "claims.missing", landed }, fix),
    ];
  }
  if (last !== undefined && last.outcome !== null)
    return last.mismatches.map((m) =>
      finding("claims.mismatch", assertionText(m, heldOf(s, [m])[0]), m, fix),
    );
  const landed = supportedOf(s).changes.length;
  if (landed === 0 && last === undefined) return [];
  const missing = { kind: "claims.missing" as const, landed };
  const text = last === undefined ? statementText(missing) : invalidClaimText(last.invalid);
  return [finding(missing.kind, text, missing, fix)];
}
