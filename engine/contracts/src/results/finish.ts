// doc.finish's result and the turn statement as they are read. The statement's text is rendered from its fields, so
// the account and the facts cannot drift apart.
import type { CorrectedCall } from "@agentic-office/tools";
import type { TurnStatement } from "../checks.ts";
import type { PdfViewSwitches } from "../pdf/projection.ts";
import { FB_VIEW } from "../pdf-view/words.ts";
import type { InputIssue } from "../refusal.ts";
import { plural } from "../view/lines.ts";
import { notDoneLine, notDoneText, renderCard } from "./check.ts";
import { reasonLines } from "./reason.ts";
import { renderDeckCard } from "./deck-card.ts";
import { renderSheetCard } from "./sheet-card.ts";
import { type Line } from "./text.ts";

const SAVED: { readonly [K in TurnStatement["documents"][number]["applied"]]: string } = {
  applied: "saved",
  applied_with_conflicts: "saved, with changes a person's edit displaced",
  failed_checks: "These changes failed ao's checks and were not saved",
  nothing_to_apply: "nothing to save",
};

const savedText = (d: {
  readonly committed: string | null;
  readonly applied: keyof typeof SAVED;
}): string =>
  d.committed === null ? SAVED[d.applied] : `${SAVED[d.applied]} as version ${d.committed}`;

/** A PDF's card, named as the session's switches say; one the turn left as it was shows what did not land. */
function pdfLines(s: Omit<TurnStatement, "text">, arm: PdfViewSwitches): string[] {
  return (s.pdfs ?? []).flatMap((d) => {
    const unchanged = d.applied === "nothing_to_apply" && d.changes.length === 0;
    const card = unchanged
      ? d.card.notDone.map((n) => `Not done: ${notDoneText(n)}.`)
      : renderCard(d.card, arm).split("\n");
    return [`${d.card.doc}: ${savedText(d)}`, ...card];
  });
}

/** The statement's text, from its other fields. `arm`: the session's PDF switches, when the turn holds a PDF. */
export function renderStatement(
  s: Omit<TurnStatement, "text">,
  arm: PdfViewSwitches = FB_VIEW,
): string {
  const lines = [`TURN ${s.terminal} · outcome ${s.outcome} · checks ${s.checks}`];
  for (const d of s.documents) {
    // A document the turn left as it was shows no card: "nothing to save" says so, then only what did not land.
    const unchanged = d.applied === "nothing_to_apply" && d.changes.length === 0;
    const card = unchanged ? notDoneLine(d.card) : renderCard(d.card).split("\n");
    lines.push(`${d.card.doc}: ${savedText(d)}`, ...card);
  }
  for (const w of s.workbooks ?? []) {
    const saved =
      w.committed === null ? SAVED[w.applied] : `${SAVED[w.applied]} as version ${w.committed}`;
    const unchanged = w.applied === "nothing_to_apply" && w.changes.length === 0;
    lines.push(
      `${w.card.doc}: ${saved}`,
      ...(unchanged ? [] : renderSheetCard(w.card).split("\n")),
    );
  }
  for (const d of s.decks ?? []) {
    const unchanged = d.applied === "nothing_to_apply" && d.changes.length === 0;
    lines.push(
      `${d.card.doc}: ${savedText(d)}`,
      ...(unchanged ? [] : renderDeckCard(d.card).split("\n")),
    );
  }
  lines.push(...pdfLines(s, arm));
  for (const u of s.unconfirmed ?? []) lines.push(`not confirmed: ${u.text}`);
  lines.push(`claim: first ${s.claim.first}, final ${s.claim.final}`);
  return lines.join("\n");
}

/** A claim not accepted at its last attempt, as every surface says it: the folder's doc_save says it too. */
export const CLOSED_WITH_MISMATCH =
  "no attempts left: the turn was closed and the mismatch recorded";

/** A claim parseClaim refused, as the invalid_input refusal of any other tool states it. */
function invalidLines(issues: readonly InputIssue[]): Line[] {
  return reasonLines({ code: "invalid_input", issues });
}

/** One line for the end-of-turn check: why the last doc.finish was not read as a claim. */
export function invalidClaimText(issues: readonly InputIssue[]): string {
  return `the last doc.finish was not read as a claim: ${invalidLines(issues)
    .map((l) => l.text)
    .join(" ")}`;
}

/** One line for the end-of-turn check: a write landed after the closing call, which the turn then saved again. */
export const reopenedText = (landed: number): string =>
  `you changed the document after your closing call: send the closing call again (${plural(landed, "block")} changed this turn)`;

/** The doc.finish call that claims these changes: the fix for claims.missing. */
export function finishFix(
  changes: readonly { readonly anchor: string; readonly now: string }[],
): CorrectedCall {
  return {
    tool: "doc.finish",
    input: {
      outcome: "edited",
      changes: changes.map((c) => ({ anchor: c.anchor, now: c.now, summary: "…" })),
    },
  };
}
