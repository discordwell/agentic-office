// The hard checks: package, honesty, scope and round trip over one draft, and the claims check over the turn's
// claim. A check that lacks the facts is silent, never a pass it cannot back.
import type {
  CheckContext,
  CheckResult,
  ClaimMismatch,
  DocState,
  NotChecked,
  ProposalEntry,
} from "@agentic-office/contracts";
import type { Steps } from "@agentic-office/contracts/turns";
import { compareSteps } from "../compare/compare.ts";
import { savePackage } from "../opc/index.ts";
import { checkHonesty, withDecisions } from "./honesty.ts";
import { engineKeeps } from "./kept.ts";
import { checkPackage, checkRoundTrip } from "./package.ts";
import { scanSteps } from "./scan.ts";
import { checkScope } from "./scope.ts";

export {
  byAnchor,
  differences,
  flattenControls,
  formattedBlocks,
  keyedStories,
  kindOnly,
  labelsOf,
  shownStories,
  tableBlocks,
  tablesIn,
  type Difference,
  type Shown,
} from "./blocks.ts";
export { checkClaim, undisclosed, type ClaimDoc, type ClaimFacts } from "./claims.ts";
export { checkPackage, checkRoundTrip } from "./package.ts";
export { scan, type Scan } from "./scan.ts";
export { canonical, storyPrints, type Print, type StoryPrint } from "./structure.ts";
export { checkHonesty, withDecisions } from "./honesty.ts";
export { engineKept } from "./kept.ts";
export { contrast } from "./sheet-look.ts";

/** What the checks never cover. Every report lists all four. */
export const NOT_CHECKED: readonly NotChecked[] = [
  { what: "page_layout", why: "no renderer in this version" },
  { what: "word_opens_without_repair", why: "Word is not run" },
  { what: "render", why: "no renderer in this version" },
  { what: "spelling", why: "not checked in this version" },
];

/**
 * The four hard checks of one draft against the base its proposal was applied to. The entries are the proposal's;
 * what the receipts declared reaches the checks through ctx.
 */
export function checkDraft(
  base: DocState,
  draft: DocState,
  entries: readonly ProposalEntry[],
  ctx: CheckContext,
): readonly CheckResult[] {
  const bytes = savePackage(draft.doc);
  return [
    checkPackage(base, draft, bytes, ctx.limits),
    checkHonesty(base, draft, ctx, engineKeeps(entries)),
    checkScope(base, draft, ctx),
    checkRoundTrip(draft, bytes, ctx.limits),
  ];
}

/** What the checks of a draft look at, worked out in steps: each then finds it as it was kept. */
export function* checksAhead(base: DocState, draft: DocState, ctx: CheckContext): Steps<void> {
  yield* scanSteps(base.doc);
  yield* scanSteps(draft.doc);
  yield* compareSteps(withDecisions(base, ctx), draft);
}

/** The claims check as a result: silent before any claim, failing on each mismatch or a missing claim. */
export function claimsResult(
  claim: "none" | "missing" | readonly ClaimMismatch[],
  changedBlocks: number,
): CheckResult {
  if (claim === "none") return { check: "claims", state: "silent", statements: [] };
  if (claim === "missing")
    return changedBlocks === 0
      ? { check: "claims", state: "silent", statements: [] }
      : {
          check: "claims",
          state: "fail",
          statements: [{ kind: "claims.missing", landed: changedBlocks }],
        };
  return {
    check: "claims",
    state: claim.length === 0 ? "pass" : "fail",
    statements: claim.map((mismatch) => ({ kind: "claims.mismatch", mismatch })),
  };
}
