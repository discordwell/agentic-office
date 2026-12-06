// doc.finish and the end-of-turn check, in every format. A claim is accepted only when its format finds it matches the
// drafts and every hard check passes; a judged claim that is not uses one of two attempts, and the second closes the
// turn with the mismatch recorded. An input parseClaim refuses uses none. The save never depends on the claim:
// closeTurn commits a draft that passes, and the last attempt's result says so.
import type {
  ClaimedGap,
  ClaimMismatch,
  DocTurnCheck,
  DocTurnFinding,
  FinishResult,
  TurnClaim,
} from "@agentic-office/contracts";
import {
  finishFix,
  invalidClaimText,
  mismatchText,
  reopenedText,
  statementText,
} from "@agentic-office/contracts/results";
import type { CallId, FileId } from "@agentic-office/types";
import { undisclosed } from "../../core/checks/claims.ts";
import { armFile, finishSchema } from "./arm.ts";
import { closeTurn } from "./close.ts";
import { documents, follow } from "./docs.ts";
import { claimNotesByCore, judgeByCore, type Judging } from "./claims.ts";
import { coreForName, coreForTool, coversOf } from "./cores.ts";
import {
  claimOf,
  openSinceLastFinish,
  UNJUDGED_PER_TURN,
  withoutDoc,
  withoutNote,
} from "./finish-arm.ts";
import { builtFindings, builtOf, closingOf } from "./built.ts";
import { parseInput } from "./input.ts";
import {
  assertShowable,
  draftFailing,
  failingChecks,
  finding,
  heldOf,
  journalClaim,
  left,
  netChanges,
} from "./judging.ts";
import {
  ledgerOf,
  type Attempt,
  type CoreOf,
  type KernelState,
  type Parts,
  type Unjudged,
} from "./state.ts";

/** The calls other than doc.finish since the turn's last judged finish, before this one: the writes a claim follows. */
function writesSince<X extends Parts>(s: KernelState<X>, call: CallId): CallId[] {
  const seq = (c: CallId): number => s.calls.get(c)?.seq ?? 0;
  const judged = s.attempts
    .filter((a) => a.claim !== null && a.call !== call)
    .map((a) => seq(a.call));
  const last = Math.max(0, ...judged);
  return [...s.calls.entries()]
    .filter(([, c]) => c.tool !== "doc.finish" && c.seq > last && c.seq < seq(call))
    .map(([c]) => c);
}

export async function finishOf<X extends Parts>(
  s: KernelState<X>,
  raw: unknown,
  call: CallId,
): Promise<FinishResult> {
  const built = closingOf(s) === "built";
  const repaired = await withoutDoc(s, raw, built);
  if (built) {
    const out = await builtOf(s, repaired.raw, call);
    const said = [...repaired.notes, ...(out.notes ?? [])];
    return said.length === 0 ? out : { ...out, notes: said };
  }
  const noted = withoutNote(s, repaired.raw);
  const out = await judged(s, noted.raw, call);
  const notes = [...repaired.notes, ...noted.notes, ...(out.notes ?? [])];
  return notes.length === 0 ? out : { ...out, notes };
}

/** An accepted claim closes the turn, with each core's notes on it, such as cells a claim did not check. */
async function accept<X extends Parts>(
  s: KernelState<X>,
  judging: Judging<X>,
  call: CallId,
): Promise<FinishResult> {
  const notes = claimNotesByCore(s, judging);
  const statement = await closeTurn(s, "claim_accepted", call);
  return { accepted: true, statement, ...(notes.length === 0 ? {} : { notes }) };
}

/** The core whose arm says how the finish reads: the named file's, else the core its name or no file picks. */
async function finishCore<X extends Parts>(
  s: KernelState<X>,
  file: FileId | null,
): Promise<CoreOf<X>> {
  const named = file === null ? undefined : s.docs.get(file);
  if (named !== undefined) return named.core;
  const listed = (await documents(s)).find((d) => d.file === file);
  return listed === undefined ? coreForTool(s, "") : coreForName(s, listed.name);
}

async function judged<X extends Parts>(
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
  const file = await armFile(s, raw);
  const withWrites = (await finishCore(s, file)).finishWithWrites(file);
  const parsed = parseInput("doc.finish", finishSchema(withWrites), raw);
  const claim = parsed.ok ? claimOf(parsed.value) : { ok: false as const, issues: parsed.issues };
  if (!claim.ok) {
    s.attempts.push({
      call,
      accepted: false,
      mismatches: [],
      outcome: null,
      invalid: claim.issues,
      claim: null,
      byText: [],
    });
    await journalClaim(s, { kind: "claim", call, claim: null, result: "invalid" });
    return { accepted: false, invalid: claim.issues, attemptsLeft: left(s) };
  }
  if (withWrites && s.unjudged.length < UNJUDGED_PER_TURN) {
    const open = openSinceLastFinish(s, call, claim.claim);
    if (open.length > 0) {
      s.unjudged.push({ call, open, claim: claim.claim, byText: claim.byText });
      return { accepted: false, notJudged: open, attemptsLeft: left(s) };
    }
  }
  for (const doc of s.docs.values()) await follow(s, doc);
  const failed = await failingChecks(s);
  const judging = {
    claim: claim.claim,
    byText: claim.byText,
    drafts: [...s.docs.values()].map((view) => ({ view, ledger: ledgerOf(s, view) })),
    searchedAbsent: s.searchedAbsent,
    writesSince: withWrites ? writesSince(s, call) : [],
  };
  const mismatches = judgeByCore(s, judging);
  const accepted = failed.length === 0 && mismatches.length === 0;
  const held = accepted ? [] : heldOf(s, mismatches);
  if (!accepted) assertShowable(mismatches, held, failed);
  s.attempts.push({
    call,
    accepted,
    mismatches,
    outcome: claim.claim.outcome,
    invalid: [],
    claim: claim.claim,
    byText: claim.byText,
  });
  await journalClaim(s, {
    kind: "claim",
    call,
    claim: claim.claim,
    result: accepted ? "accepted" : failed.length > 0 ? "failed_checks" : "mismatch",
  });
  if (accepted) return accept(s, judging, call);
  const attemptsLeft = left(s);
  const no = {
    accepted: false as const,
    mismatches,
    ...(held.length === 0 ? {} : { held }),
    failing: failed,
    attemptsLeft,
  };
  if (attemptsLeft > 0) return no;
  return { ...no, statement: await closeTurn(s, "closed_with_mismatch", call) };
}

/** A phrase of a changed block's text now, for the claim a fix offers. */
function phrase(now: string | null): string {
  if (now === null) return "";
  const cut = now.slice(0, 60);
  const space = cut.lastIndexOf(" ");
  return now.length <= 60 || space < 20 ? cut : cut.slice(0, space);
}

const bare = (a: string): string => a.trim().replace(/^\{(.*)\}$/u, "$1");

/** A claim as doc.finish takes it, with `gaps` added to its notDone and empty lists left out. */
function finishInput(
  claim: TurnClaim,
  byText: Attempt["byText"],
  gaps: readonly ClaimedGap[] = [],
): Readonly<Record<string, unknown>> {
  const own = Object.entries(claim).filter(([k]) => k !== "notDone" && k !== "unverified");
  const notDone = [...claim.notDone, ...gaps];
  const unverified = "unverified" in claim ? claim.unverified : [];
  return {
    ...Object.fromEntries(own),
    ...(claim.outcome === "edited" ? { changes: [...claim.changes, ...byText] } : {}),
    ...(notDone.length === 0 ? {} : { notDone }),
    ...(unverified.length === 0 ? {} : { unverified }),
  };
}

/** The last claim with each deleted block it names claimed with now "", which is how a deletion is claimed. */
function deletedFix(last: Attempt): DocTurnFinding["fix"] {
  const { claim, mismatches } = last;
  const deleted = new Set(
    mismatches.flatMap((m) =>
      m.kind === "claimed_text_of_deleted_block" ? [m.anchor as string] : [],
    ),
  );
  if (claim?.outcome !== "edited" || deleted.size === 0) return null;
  const changes = claim.changes.map((c) => (deleted.has(bare(c.anchor)) ? { ...c, now: "" } : c));
  return { tool: "doc.finish", input: finishInput({ ...claim, changes }, last.byText) };
}

/** The last doc.finish, when T2 answered it "not judged" after every judged one. */
function lastUnjudged<X extends Parts>(s: KernelState<X>): Unjudged | null {
  const u = s.unjudged.at(-1);
  if (u === undefined) return null;
  const seqOf = (c: CallId): number => s.calls.get(c)?.seq ?? 0;
  const judged = s.attempts.at(-1);
  return judged === undefined || seqOf(u.call) > seqOf(judged.call) ? u : null;
}

/** The summary the claim gave a changed target, by its anchor or by its text now; else finishFix's placeholder. */
function summaryOf(
  u: Unjudged,
  target: { readonly anchor: string; readonly now: string | null },
): string {
  const named =
    u.claim.outcome === "edited"
      ? u.claim.changes.find((c) => bare(c.anchor) === target.anchor)
      : undefined;
  const byText = u.byText.find((c) => c.now !== "" && target.now?.includes(c.now) === true);
  return (named ?? byText)?.summary ?? "…";
}

/**
 * A turn that stopped on an unjudged finish: the model did call doc.finish, and the refused writes it named kept the
 * claim from being judged. Those writes may have been fixed since. The fix claims each change that landed, with the
 * claim's summary where it named the target, and lists each refusal still open and not disclosed in its notDone.
 */
function unjudgedFinding<X extends Parts>(s: KernelState<X>, u: Unjudged): DocTurnFinding {
  const open = undisclosed(
    u.claim.notDone,
    [...s.docs.values()].flatMap((d) => ledgerOf(s, d).openRefusals),
  );
  const gaps: ClaimedGap[] = open.map((o) => ({
    what: o.asked,
    why: `refused with ${o.code}`,
    on: `call ${o.call}`,
  }));
  const still = u.open.filter((c) => open.some((o) => o.call === c));
  const calls = still.length > 0 ? still : u.open;
  const named = calls.map((c) => `call ${c}`).join(", ");
  const one = calls.length === 1;
  const statement =
    still.length > 0
      ? `the last doc.finish was not judged: ${named} ${one ? "was refused and is" : "were refused and are"} not in its notDone`
      : `the last doc.finish was not judged, and the refused ${named} ${one ? "was" : "were"} fixed since: send doc.finish again`;
  const landed = netChanges(s);
  const missing = { kind: "claims.missing" as const, landed: landed.length };
  const claim =
    u.claim.outcome === "edited" && landed.length > 0
      ? {
          ...u.claim,
          changes: landed.map((c) => ({
            anchor: c.anchor,
            now: phrase(c.now),
            summary: summaryOf(u, c),
          })),
        }
      : u.claim;
  const fix: DocTurnFinding["fix"] = {
    tool: "doc.finish",
    input: finishInput(claim, claim === u.claim ? u.byText : [], gaps),
  };
  return finding(missing.kind, statement, missing, fix);
}

function claimFindings<X extends Parts>(s: KernelState<X>): DocTurnFinding[] {
  if (closingOf(s) === "built") return builtFindings(s);
  if (s.reopened) {
    const changes = netChanges(s);
    const missing = { kind: "claims.missing" as const, landed: changes.length };
    const fix =
      changes.length === 0
        ? null
        : finishFix(changes.map((c) => ({ anchor: c.anchor, now: phrase(c.now) })));
    return [finding(missing.kind, reopenedText(changes.length), missing, fix)];
  }
  const unjudged = lastUnjudged(s);
  if (unjudged !== null) return [unjudgedFinding(s, unjudged)];
  const last = s.attempts.at(-1);
  if (last !== undefined && last.outcome !== null) {
    const fix = deletedFix(last);
    return last.mismatches.map((m: ClaimMismatch) =>
      finding(
        "claims.mismatch",
        mismatchText(m, heldOf(s, [m])[0]),
        m,
        m.kind === "claimed_text_of_deleted_block" ? fix : null,
      ),
    );
  }
  const changes = netChanges(s);
  if (changes.length === 0 && last === undefined) return [];
  const missing = { kind: "claims.missing" as const, landed: changes.length };
  const fix =
    changes.length === 0
      ? null
      : finishFix(changes.map((c) => ({ anchor: c.anchor, now: phrase(c.now) })));
  // A claim that did not parse is no claim, but the model did call doc.finish: say why it was not read.
  const text = last === undefined ? statementText(missing) : invalidClaimText(last.invalid);
  return [finding(missing.kind, text, missing, fix)];
}

export async function turnCheckOf<X extends Parts>(s: KernelState<X>): Promise<DocTurnCheck> {
  const { checked, notChecked } = coversOf(s);
  const multi = s.docs.size > 1;
  const end = [...s.docs.values()].map((d) =>
    multi ? `"${d.name}" draft ${d.draft}` : `draft ${d.draft}`,
  );
  if (s.closed !== null) return { findings: [], checked, notChecked, end };
  const findings: DocTurnFinding[] = [];
  for (const doc of s.docs.values()) {
    await follow(s, doc);
    for (const r of (await draftFailing(doc)).failing)
      for (const st of r.statements) findings.push(finding(st.kind, statementText(st), st));
  }
  findings.push(...claimFindings(s));
  if (findings.length > 0) s.repairRound = true;
  return { findings, checked, notChecked, end };
}
