// The claim the drafts support, as a doc.finish call the model can send back (a claim not accepted says what it should
// have been): the sent entries that hold, then each change they leave unclaimed by its anchor with a phrase of what it
// holds now and what the change is ("moved"), so it carries no "…" and adds only what the mismatches ask; every layout
// defect a write added in unverified; every open refusal, displaced op and unanswered call in notDone. Each draft
// gives its part by its own core (kernel/supported.ts).
import type { FontMetricsSource, RefusalFacts } from "@agentic-office/contracts";
import { deckLayoutStatements } from "../../core/checks/deck-turn.ts";
import type { KernelState, Parts } from "../kernel/state.ts";
import { supportedOf } from "../kernel/supported.ts";
import { heldEntries } from "./claims.ts";
import type { DeckView } from "./types.ts";

type Input = Readonly<Record<string, unknown>>;
type CorrectedCall = NonNullable<RefusalFacts["corrected"]>;
const isRecord = (v: unknown): v is Input =>
  typeof v === "object" && v !== null && !Array.isArray(v);
const bare = (a: string): string => a.trim().replace(/^\{(.*)\}$/u, "$1");

/** A phrase of a unit's text now: its first 60 characters, cut at a word. */
function phrase(now: string | null): string {
  if (now === null) return "";
  const cut = now.slice(0, 60);
  const space = cut.lastIndexOf(" ");
  return now.length <= 60 || space < 20 ? cut : cut.slice(0, space);
}

function summaryOf(sent: unknown, anchor: string, what: string): string {
  const changes =
    isRecord(sent) && Array.isArray(sent["changes"]) ? (sent["changes"] as unknown[]) : [];
  for (const c of changes)
    if (
      isRecord(c) &&
      typeof c["anchor"] === "string" &&
      typeof c["summary"] === "string" &&
      bare(c["anchor"]) === anchor
    )
      return c["summary"];
  return what;
}

const DEFECT: Readonly<Record<string, string>> = {
  "layout.overflow_added": "overflows its box",
  "layout.overlap_added": "overlaps another piece",
  "layout.off_slide_added": "sits off the slide",
};

/** Each layout defect a write added to a deck draft, as unverified names it: the deck core's `unverified`. */
export function deckUnverified(deck: DeckView, fonts: FontMetricsSource): string[] {
  return deckLayoutStatements(deck.base, deck.state, fonts).flatMap((st) =>
    st.kind === "layout.fit_not_computed"
      ? []
      : [`{${st.anchor}} ${DEFECT[st.kind] ?? "has a layout defect"}`],
  );
}

/** The changes a sent claim names, as doc.finish parses them; none when it sent no list. */
function sentChanges(sent: unknown): { anchor: string; now: string; summary: string }[] {
  const list =
    isRecord(sent) && Array.isArray(sent["changes"]) ? (sent["changes"] as unknown[]) : [];
  return list.flatMap((c) =>
    isRecord(c) && typeof c["anchor"] === "string"
      ? [
          {
            anchor: c["anchor"],
            now: typeof c["now"] === "string" ? c["now"] : "",
            summary: typeof c["summary"] === "string" ? c["summary"] : "",
          },
        ]
      : [],
  );
}

export function deckClaimFix<X extends Parts>(s: KernelState<X>, sent: unknown): CorrectedCall {
  const supported = supportedOf(s);
  const changes: { anchor: string; now: string; summary: string }[] = [];
  for (const view of s.docs.values()) {
    const deck = view.core.format === "pptx" ? (view as unknown as DeckView) : null;
    const held = deck === null ? null : heldEntries(deck, sentChanges(sent));
    changes.push(...(held?.kept ?? []));
    const mine = supported.changes.filter((c) => c.doc === view.name);
    for (const c of mine.filter((x) => held?.covered.has(x.anchor) !== true))
      changes.push({
        anchor: c.anchor,
        now: phrase(c.now),
        summary: summaryOf(sent, c.anchor, c.what ?? "…"),
      });
  }
  const outcome = changes.length > 0 ? "edited" : "no_change";
  const input: Record<string, unknown> =
    outcome === "edited" ? { outcome, changes } : { outcome, why: "already_satisfied" };
  if (supported.unverified.length > 0) input["unverified"] = supported.unverified;
  if (supported.notDone.length > 0) input["notDone"] = supported.notDone;
  return { tool: "doc.finish", input };
}
