// redline ("edit, then diff"): the earlier version's package with each writable difference to the later one written as
// tracked revisions under one stamp, through the batch writer (ops/write.ts), which numbers every revision above
// every id in the package. Revisions already in `a` are left as they are, and a difference inside another author's
// pending change is refused, as an edit there is. Before it returns, the redline is checked: accepting what it wrote
// gives `b`'s text block by block, but for what it lists as unwritable, and rejecting it gives `a`'s. A redline that
// fails that is a core fault, never returned.
import type {
  ApplyContext,
  CompareRefusal,
  CompareSide,
  DocState,
  RedlineOutcome,
} from "@agentic-office/contracts";
import type { DraftRev, OpId, ProposalId, RevisionKey, TurnStamp } from "@agentic-office/types";
import { AnchorMapMismatch, bindAnchors, type BoundDoc } from "../anchors/bind.ts";
import { inheritAnchors } from "../anchors/inherit.ts";
import { viewOf } from "../projection/view.ts";
import { acceptRevisions, rejectRevisions } from "../revisions/write/index.ts";
import { writePlans } from "../ops/write.ts";
import { compareSides, type Compared } from "./compare.ts";
import { expectedTexts, shownTexts, textsDiffer } from "./guard.ts";
import { plansOf } from "./plans.ts";
import {
  CONTROL_SHEET_ARM,
  CONTROL_SHEET_VIEW,
  CONTROL_SWITCHES,
  CONTROL_DECK_ARM,
  CONTROL_DECK_VIEW,
  CONTROL_PDF_ARM,
  CONTROL_PDF_VIEW,
} from "@agentic-office/contracts";

const fault = (id: string): { readonly ok: false; readonly refusal: CompareRefusal } => ({
  ok: false,
  refusal: { code: "core_fault", id },
});

function contextOf(stamp: TurnStamp): ApplyContext {
  return {
    actor: { principal: "compare", kind: "person", author: stamp.author },
    mode: "tracked",
    stamp,
    proposal: `redline:${stamp.date}` as ProposalId,
    firstOp: 1 as OpId,
    policy: {
      modeOf: () => "tracked",
      protectedParts: () => [],
      docArm: () => CONTROL_SWITCHES,
      sheetView: () => CONTROL_SHEET_VIEW,
      sheetArm: () => CONTROL_SHEET_ARM,
      deckView: () => CONTROL_DECK_VIEW,
      deckArm: () => CONTROL_DECK_ARM,
      pdfView: () => CONTROL_PDF_VIEW,
      pdfArm: () => CONTROL_PDF_ARM,
      maxOpsPerTurn: Number.MAX_SAFE_INTEGER,
    },
    displaced: [],
    draft: 1 as DraftRev,
  };
}

function bound(a: DocState): BoundDoc | null {
  try {
    return bindAnchors(viewOf(a.doc), a.anchors);
  } catch (error) {
    if (error instanceof AnchorMapMismatch) return null;
    throw error;
  }
}

/** Accepting the keys gives what the compare says a redline gives, and rejecting them gives `a`. */
function honest(
  a: DocState,
  written: DocState,
  keys: readonly RevisionKey[],
  compared: Compared,
): string | null {
  let accepted: DocState;
  let rejected: DocState;
  try {
    accepted = acceptRevisions(written, keys);
    rejected = rejectRevisions(written, keys);
  } catch (error) {
    return `review: ${error instanceof Error ? error.message : String(error)}`;
  }
  const expected = expectedTexts(compared);
  const acceptDiff = textsDiffer(expected, shownTexts(accepted.doc));
  if (acceptDiff !== null) return `accepting the redline: ${acceptDiff}`;
  const rejectDiff = textsDiffer(shownTexts(a.doc), shownTexts(rejected.doc));
  return rejectDiff === null ? null : `rejecting the redline: ${rejectDiff}`;
}

/** `a` with every writable difference to `b` written as tracked revisions under `stamp`. */
export function redline(a: DocState, b: CompareSide, stamp: TurnStamp): RedlineOutcome {
  const r = compareSides(a, b);
  if (!r.ok) return r;
  const compared = r.compared;
  const at = bound(a);
  if (at === null) return fault("the earlier version's anchors do not fit it");
  const ctx = contextOf(stamp);
  const planned = plansOf(compared, at, stamp);
  if (!planned.ok) return planned;
  const done = (state: DocState, revisions: readonly RevisionKey[]): RedlineOutcome => ({
    ok: true,
    redline: { state, list: compared.list, revisions, notWritten: compared.list.unwritable },
  });
  if (planned.plans.length === 0) return done(a, []);
  const written = writePlans(a, at.view.wdoc, planned.plans, ctx);
  if (!written.ok) return fault(`write: ${JSON.stringify(written.reason)}`);
  let anchors;
  try {
    anchors = inheritAnchors(a.anchors, written.effect, ctx.draft);
  } catch (error) {
    if (error instanceof AnchorMapMismatch) return fault(`anchors: ${error.message}`);
    throw error;
  }
  const state: DocState = { doc: written.doc, anchors };
  if (bound(state) === null) return fault("the redline and its anchors differ");
  const problem = honest(a, state, written.effect.revisions, compared);
  return problem === null ? done(state, written.effect.revisions) : fault(problem);
}
