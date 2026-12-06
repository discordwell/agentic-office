// An anchor a call names, checked against the draft: reads resolve with this, and writes check the grammar with it.
// A miss names the live anchors nearest what was typed, as the core's write path does, so retryFor can offer the
// one corrected call.
import type { AnchorCandidate, DocState, RefusalReason } from "@agentic-office/contracts";
import { checkAnchor, nearestIssued, type AnchorId } from "@agentic-office/types";
import { anchorFate, NEAREST } from "../../core/anchors/index.ts";
import { byAnchor, shownStories } from "../../core/checks/index.ts";

type Resolved =
  | { readonly ok: true; readonly anchor: AnchorId }
  | { readonly ok: false; readonly reason: RefusalReason };

const SHOWN = 120;

/** These anchors as typo candidates, keeping only those of a block the draft shows. */
function candidates(state: DocState, anchors: readonly AnchorId[]): AnchorCandidate[] {
  const shown = byAnchor(shownStories(state) ?? []);
  return anchors.flatMap((anchor) => {
    const block = shown.get(anchor);
    return block === undefined ? [] : [{ anchor, text: block.text.slice(0, SHOWN), why: "typo" }];
  });
}

/** The grammar check: a malformed anchor is refused with the live anchors nearest it. */
export function wellFormed(state: DocState, text: string): Resolved {
  const parsed = checkAnchor(text);
  if (parsed.ok) return parsed;
  const live = new Set(byAnchor(shownStories(state) ?? []).keys());
  const didYouMean = candidates(state, nearestIssued(text, live, NEAREST));
  return {
    ok: false,
    reason: { code: "anchor_malformed", given: text, why: parsed.reason, didYouMean },
  };
}

/** The grammar check, then the draft: an anchor no block holds is anchor_not_found with its fate. */
export function liveAnchor(state: DocState, text: string): Resolved {
  const parsed = wellFormed(state, text);
  if (!parsed.ok) return parsed;
  const fate = anchorFate(parsed.anchor, state.anchors, new Map());
  if (fate.fate === "live") return parsed;
  const near = fate.fate === "never_issued" ? candidates(state, fate.nearest) : [];
  return {
    ok: false,
    reason: { code: "anchor_not_found", anchor: parsed.anchor, fate, candidates: near },
  };
}
