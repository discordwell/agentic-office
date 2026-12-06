// An anchor a deck call names, checked for its grammar against the draft: a malformed one is refused with the live
// anchors nearest it, each with its unit's words or label, so retryFor offers the one corrected call. Whether it
// names a unit of the draft is the ops' to say, with its fate.
import type { AnchorCandidate, RefusalReason } from "@agentic-office/contracts";
import { checkAnchor, nearestIssued, type AnchorId } from "@agentic-office/types";
import { NEAREST } from "../../core/anchors/index.ts";
import { bindDeckAnchors } from "../../core/anchors/deck-bind.ts";
import { unitText } from "../../core/deck-write/lines.ts";
import { unitAt } from "../../core/deck-write/units.ts";
import { chartTexts } from "../../core/pieces/chart.ts";
import { plainText, type DeckState } from "../../core/pieces/index.ts";

const SHOWN = 120;

export type AnchorRead =
  | { readonly ok: true; readonly anchor: AnchorId }
  | { readonly ok: false; readonly reason: RefusalReason };

/** The words a unit shows, for a candidate: its one paragraph, else its label. */
export function unitWords(state: DeckState, anchor: AnchorId): string {
  const u = unitAt(bindDeckAnchors(state.deck, state.anchors), anchor);
  if (!u.ok) return "";
  const text = unitText(u.value);
  if (text !== null) return text.slice(0, SHOWN);
  return u.value.kind === "piece" || u.value.kind === "member" ? u.value.piece.name : "";
}

/**
 * Every word a call may quote of a unit, a line each: a paragraph whole; a piece's name, its paragraphs, and a chart's
 * title, axis titles, series, categories and alt text, each text of a chart its own quote.
 */
export function quotableWords(state: DeckState, anchor: AnchorId): string {
  const u = unitAt(bindDeckAnchors(state.deck, state.anchors), anchor);
  if (!u.ok) return "";
  const text = unitText(u.value);
  if (text !== null) return text;
  if (u.value.kind !== "piece" && u.value.kind !== "member") return "";
  const p = u.value.piece;
  return [
    p.name,
    ...(p.text?.paragraphs ?? []).map(plainText),
    ...(chartTexts(state.doc, p) ?? []).map((c) => c.text),
  ].join("\n");
}

export function deckAnchor(state: DeckState, text: string): AnchorRead {
  const parsed = checkAnchor(text);
  if (parsed.ok) return parsed;
  const live = new Set(state.anchors.entries.map((e) => e.anchor));
  const didYouMean: AnchorCandidate[] = nearestIssued(text, live, NEAREST).map((anchor) => ({
    anchor,
    text: unitWords(state, anchor),
    why: "typo",
  }));
  return {
    ok: false,
    reason: { code: "anchor_malformed", given: text, why: parsed.reason, didYouMean },
  };
}
